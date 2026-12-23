import * as vscode from 'vscode';
import { computeNativeDiff } from '../diff/nativeDiff';
import { formatLabel, getLabels, resolveLocale } from '../shared/labels';
import { DiffSyncMessage, NativeDiffPayload, OfficeFormat } from '../shared/types';
import { VersionUriData } from './versionUri';

const MAX_VERSION_DIFF_BYTES = 32 * 1024 * 1024;

export interface MultiVersionParticipant {
  readonly uri: vscode.Uri;
  readonly format: OfficeFormat;
  readonly setId: string;
  readonly version: VersionUriData;
  applyDiffSync(payload: DiffSyncMessage): void;
  applyNativeDiff(payload: NativeDiffPayload): void;
  /** Plain document bytes after password decryption, when available. */
  getComparisonBytes(): Buffer | undefined;
}

export interface MultiVersionRegistration extends vscode.Disposable {
  relaySync(payload: DiffSyncMessage): void;
  /** Re-run comparison after this version's bytes became available. */
  refresh(): void;
}

interface VersionSetState {
  participants: Set<MultiVersionParticipant>;
  processing: boolean;
  pending: boolean;
  processed: WeakSet<MultiVersionParticipant>;
  baseParticipant?: MultiVersionParticipant;
  revealSent?: boolean;
}

/**
 * Keeps the previews opened by a multi-version comparison in sync. Membership
 * is encoded in the version URIs, so the same set can be reconnected after a
 * window reload while its tabs are restored. It also marks each non-base
 * version with its changes relative to the oldest selected version.
 */
export class MultiVersionCoordinator implements vscode.Disposable {
  private readonly groups = new Map<string, VersionSetState>();
  private disposed = false;

  constructor(private readonly output?: vscode.OutputChannel) {}

  register(participant: MultiVersionParticipant): MultiVersionRegistration {
    if (this.disposed || !participant.setId) {
      return { dispose() {}, relaySync() {}, refresh() {} };
    }

    let group = this.groups.get(participant.setId);
    if (!group) {
      group = {
        participants: new Set(),
        processing: false,
        pending: false,
        processed: new WeakSet(),
      };
      this.groups.set(participant.setId, group);
    }
    group.participants.add(participant);
    this.schedule(group);

    return {
      dispose: () => {
        const current = this.groups.get(participant.setId);
        if (!current) {
          return;
        }
        current.participants.delete(participant);
        if (current.participants.size === 0) {
          this.groups.delete(participant.setId);
        }
      },
      relaySync: (payload) => {
        if (this.disposed) {
          return;
        }
        const current = this.groups.get(participant.setId);
        if (!current) {
          return;
        }
        for (const target of current.participants) {
          if (target !== participant) {
            target.applyDiffSync(payload);
          }
        }
      },
      refresh: () => {
        if (this.disposed) {
          return;
        }
        const current = this.groups.get(participant.setId);
        if (current) {
          this.schedule(current);
        }
      },
    };
  }

  dispose(): void {
    this.disposed = true;
    this.groups.clear();
  }

  private schedule(group: VersionSetState): void {
    if (this.disposed || group.participants.size === 0) {
      return;
    }
    if (group.processing) {
      group.pending = true;
      return;
    }

    group.processing = true;
    void this.process(group)
      .catch((error) => {
        this.logError('Failed to compute multi-version differences', error);
      })
      .finally(() => {
        group.processing = false;
        if (group.pending) {
          group.pending = false;
          this.schedule(group);
        }
      });
  }

  private async process(group: VersionSetState): Promise<void> {
    const participants = Array.from(group.participants);
    const base = participants.find((participant) => participant.version.base);
    if (!base) {
      return;
    }

    if (group.baseParticipant !== base) {
      group.baseParticipant = base;
      group.processed = new WeakSet();
      group.revealSent = false;
    }

    const compared = participants.filter(
      (participant) =>
        participant !== base &&
        participant.format === base.format &&
        !group.processed.has(participant),
    );
    if (compared.length === 0) {
      return;
    }

    const baseBytes = base.getComparisonBytes();
    if (!baseBytes || baseBytes.length === 0 || baseBytes.length > MAX_VERSION_DIFF_BYTES) {
      return;
    }

    const locale = resolveLocale(vscode.env.language);
    const labels = getLabels(locale);
    for (const participant of compared) {
      if (group.processed.has(participant) || !group.participants.has(participant)) {
        continue;
      }
      const bytes = participant.getComparisonBytes();
      if (!bytes) {
        continue;
      }
      group.processed.add(participant);
      if (bytes.length === 0 || bytes.length > MAX_VERSION_DIFF_BYTES) {
        continue;
      }

      try {
        const result = await computeNativeDiff(
          baseBytes,
          bytes,
          participant.format,
          locale,
          labels,
        );
        if (result.modified.total > 0) {
          const reveal = !group.revealSent;
          group.revealSent = true;
          participant.applyNativeDiff({
            ...result.modified,
            reveal,
            badge: formatLabel(labels.diffComparedToBase, {
              count: result.modified.total,
            }),
          });
        }
      } catch (error) {
        this.logError('Failed to compare selected versions', error);
      }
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
