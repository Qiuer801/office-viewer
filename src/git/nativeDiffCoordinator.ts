import * as fs from 'fs';
import * as path from 'path';
import * as vscode from 'vscode';
import { computeNativeDiff } from '../diff/nativeDiff';
import { isEncryptedOfficeFile } from '../parsers/encryption';
import { getLabels, resolveLocale } from '../shared/labels';
import { DiffSyncMessage, NativeDiffPayload, OfficeFormat } from '../shared/types';
import { readVersionedBytes } from './gitService';

const MAX_NATIVE_DIFF_BYTES = 32 * 1024 * 1024;

export interface NativeDiffParticipant {
  readonly uri: vscode.Uri;
  readonly format: OfficeFormat;
  readonly viewColumn: number;
  applyNativeDiff(payload: NativeDiffPayload): void;
  applyDiffSync(payload: DiffSyncMessage): void;
  /** Plain document bytes after password decryption, when available. */
  getComparisonBytes(): Buffer | undefined;
}

export interface NativeDiffRegistration extends vscode.Disposable {
  relaySync(payload: DiffSyncMessage): void;
  /** Re-run comparison after this preview's bytes became available. */
  refresh(): void;
}

interface DiffPairSide {
  uri: vscode.Uri;
  format: OfficeFormat;
}

interface DiffResult {
  originalUri: string;
  modifiedUri: string;
  original: NativeDiffPayload;
  modified: NativeDiffPayload;
}

interface DiffGroup {
  key: string;
  label: string;
  viewColumn: number;
  participants: Set<NativeDiffParticipant>;
  result?: DiffResult;
  pending?: Promise<void>;
  refreshRequested?: boolean;
}

/**
 * VS Code renders side-by-side custom editor diffs by resolving this
 * extension's regular custom editor on both sides. Those two webviews are
 * independent, so this coordinator matches them by their shared tab label and
 * computes block/cell highlights for both previews.
 */
export class NativeDiffCoordinator implements vscode.Disposable {
  private readonly groups = new Map<string, DiffGroup>();
  private disposed = false;

  constructor(private readonly output?: vscode.OutputChannel) {}

  register(participant: NativeDiffParticipant): NativeDiffRegistration {
    const context = activeDiffContext(participant.viewColumn);
    if (!context) {
      return { dispose() {}, relaySync() {}, refresh() {} };
    }

    let group = this.groups.get(context.key);
    if (!group) {
      group = {
        key: context.key,
        label: context.label,
        viewColumn: participant.viewColumn,
        participants: new Set(),
      };
      this.groups.set(group.key, group);
    }

    group.participants.add(participant);
    void this.refresh(group);

    return {
      dispose: () => {
        const current = this.groups.get(context.key);
        if (!current) {
          return;
        }
        current.participants.delete(participant);
        if (current.participants.size === 0) {
          this.groups.delete(current.key);
        }
      },
      relaySync: (payload) => {
        this.relay(group, participant, payload);
      },
      refresh: () => {
        if (this.disposed) {
          return;
        }
        const current = this.groups.get(context.key);
        if (current) {
          void this.refresh(current);
        }
      },
    };
  }

  dispose(): void {
    this.disposed = true;
    this.groups.clear();
  }

  private async refresh(group: DiffGroup): Promise<void> {
    if (this.disposed || this.groups.get(group.key) !== group) {
      return;
    }

    if (group.result) {
      this.deliver(group);
      return;
    }

    if (group.pending) {
      group.refreshRequested = true;
      return;
    }

    const pair = pickPair(group);
    if (!pair) {
      return;
    }

    group.pending = this.compute(group, pair)
      .catch((error) => {
        this.logError('Failed to compute native diff', error);
      })
      .finally(() => {
        group.pending = undefined;
        if (group.refreshRequested) {
          group.refreshRequested = false;
          void this.refresh(group);
        }
      });
  }

  private async compute(
    group: DiffGroup,
    pair: { original: DiffPairSide; modified: DiffPairSide },
  ): Promise<void> {
    const { original, modified } = pair;

    const [originalBytes, modifiedBytes] = await Promise.all([
      participantFor(group, original.uri)?.getComparisonBytes() ??
        readBytes(original.uri),
      participantFor(group, modified.uri)?.getComparisonBytes() ??
        readBytes(modified.uri),
    ]);

    if (
      this.disposed ||
      this.groups.get(group.key) !== group ||
      !originalBytes ||
      !modifiedBytes ||
      originalBytes.length === 0 ||
      modifiedBytes.length === 0 ||
      originalBytes.length > MAX_NATIVE_DIFF_BYTES ||
      modifiedBytes.length > MAX_NATIVE_DIFF_BYTES
    ) {
      return;
    }

    // Encrypted files become comparable once the individual preview sessions
    // have decrypted them; those sessions call refresh() after loading.
    if (isEncryptedOfficeFile(originalBytes) || isEncryptedOfficeFile(modifiedBytes)) {
      return;
    }

    const locale = resolveLocale(vscode.env.language);
    const result = await computeNativeDiff(
      originalBytes,
      modifiedBytes,
      original.format,
      locale,
      getLabels(locale),
    );

    if (this.disposed || this.groups.get(group.key) !== group) {
      return;
    }

    group.result = {
      originalUri: original.uri.toString(),
      modifiedUri: modified.uri.toString(),
      original: result.original,
      modified: result.modified,
    };
    this.deliver(group);
  }

  private deliver(group: DiffGroup): void {
    const result = group.result;
    if (!result) {
      return;
    }

    for (const participant of group.participants) {
      const uri = participant.uri.toString();
      if (uri === result.originalUri) {
        participant.applyNativeDiff(result.original);
      } else if (uri === result.modifiedUri) {
        participant.applyNativeDiff(result.modified);
      }
    }
  }

  private relay(
    group: DiffGroup,
    sender: NativeDiffParticipant,
    payload: DiffSyncMessage,
  ): void {
    if (this.disposed || this.groups.get(group.key) !== group) {
      return;
    }

    const senderUri = sender.uri.toString();
    const targets: NativeDiffParticipant[] = [];
    const result = group.result;
    if (result) {
      let targetUri: string;
      if (senderUri === result.originalUri) {
        targetUri = result.modifiedUri;
      } else if (senderUri === result.modifiedUri) {
        targetUri = result.originalUri;
      } else {
        return;
      }
      for (const participant of group.participants) {
        if (participant !== sender && participant.uri.toString() === targetUri) {
          targets.push(participant);
        }
      }
    } else {
      for (const participant of group.participants) {
        if (
          participant !== sender &&
          participant.format === sender.format &&
          participant.uri.toString() !== senderUri
        ) {
          targets.push(participant);
        }
      }
    }

    for (const target of targets) {
      target.applyDiffSync(payload);
    }
  }

  private logError(message: string, error: unknown): void {
    if (!this.output) {
      return;
    }
    const detail = error instanceof Error ? (error.stack ?? error.message) : String(error);
    this.output.appendLine(`[${new Date().toISOString()}] ${message}`);
    this.output.appendLine(detail);
  }
}

function activeDiffContext(viewColumn: number): { key: string; label: string } | undefined {
  const group = vscode.window.tabGroups.all.find((item) => item.viewColumn === viewColumn);
  const tab = group?.activeTab;
  if (!tab) {
    return undefined;
  }

  const input = (tab as unknown as { input?: unknown }).input;
  if (input !== undefined && input !== null) {
    return undefined;
  }
  if (!tab.label.includes('↔')) {
    return undefined;
  }

  return {
    key: `${viewColumn}|${tab.label}`,
    label: tab.label,
  };
}

function pickPair(
  group: DiffGroup,
): { original: DiffPairSide; modified: DiffPairSide } | undefined {
  const unique = new Map<string, NativeDiffParticipant>();
  for (const participant of group.participants) {
    const key = participant.uri.toString();
    if (!unique.has(key)) {
      unique.set(key, participant);
    }
  }

  const entries = Array.from(unique.values());
  for (let first = 0; first < entries.length - 1; first += 1) {
    for (let second = first + 1; second < entries.length; second += 1) {
      const a = entries[first];
      const b = entries[second];
      if (a.format !== b.format) {
        continue;
      }
      const ordered = orderSides(group.label, a.uri, b.uri);
      return {
        original: { uri: ordered.original, format: a.format },
        modified: { uri: ordered.modified, format: a.format },
      };
    }
  }

  return undefined;
}

function orderSides(label: string, first: vscode.Uri, second: vscode.Uri): {
  original: vscode.Uri;
  modified: vscode.Uri;
} {
  const parts = label.split('↔').map((part) => part.trim());
  if (parts.length === 2 && parts[0] !== parts[1]) {
    const [leftLabel, rightLabel] = parts;
    const firstName = displayName(first);
    const secondName = displayName(second);

    const firstIsLeft = labelMatches(leftLabel, firstName);
    const firstIsRight = labelMatches(rightLabel, firstName);
    const secondIsLeft = labelMatches(leftLabel, secondName);
    const secondIsRight = labelMatches(rightLabel, secondName);

    if (firstIsLeft && secondIsRight && !firstIsRight && !secondIsLeft) {
      return { original: first, modified: second };
    }
    if (secondIsLeft && firstIsRight && !secondIsRight && !firstIsLeft) {
      return { original: second, modified: first };
    }
  }

  const firstRank = schemeRank(first);
  const secondRank = schemeRank(second);
  if (firstRank > secondRank) {
    return { original: second, modified: first };
  }
  if (secondRank > firstRank) {
    return { original: first, modified: second };
  }

  return { original: first, modified: second };
}

function displayName(uri: vscode.Uri): string {
  const raw = path.posix.basename(uri.path);
  try {
    return decodeURIComponent(raw);
  } catch {
    return raw;
  }
}

function labelMatches(labelPart: string, name: string): boolean {
  const clean = labelPart.trim();
  return clean === name || clean.startsWith(`${name} `);
}

function participantFor(
  group: DiffGroup,
  uri: vscode.Uri,
): NativeDiffParticipant | undefined {
  const target = uri.toString();
  for (const participant of group.participants) {
    if (participant.uri.toString() === target) {
      return participant;
    }
  }
  return undefined;
}

function schemeRank(uri: vscode.Uri): number {
  if (uri.scheme === 'file') {
    return 3;
  }
  if (uri.scheme === 'git') {
    const ref = gitRef(uri);
    return ref === '' || ref === '~' ? 2 : 1;
  }
  return 0;
}

function gitRef(uri: vscode.Uri): string | undefined {
  try {
    const query = JSON.parse(uri.query) as { ref?: unknown };
    return typeof query.ref === 'string' ? query.ref : undefined;
  } catch {
    return undefined;
  }
}

async function readBytes(uri: vscode.Uri): Promise<Buffer | undefined> {
  try {
    if (uri.scheme === 'file' && !fs.existsSync(uri.fsPath)) {
      return undefined;
    }
    return Buffer.from(await readVersionedBytes(uri));
  } catch {
    return undefined;
  }
}
