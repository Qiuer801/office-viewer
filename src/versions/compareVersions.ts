import { randomBytes } from 'crypto';
import * as path from 'path';
import * as vscode from 'vscode';
import { listGitFileVersions } from '../git/gitService';
import { reportDiffError } from '../git/semanticDiff';
import { getFormatForUri, VIEW_TYPE } from '../officeFormats';
import { formatLabel, getLabels, resolveLocale } from '../shared/labels';
import { createVersionUri, parseVersionUri, VersionSource } from './versionUri';

export const MAX_COMPARE_VERSIONS = 5;
const MAX_COMMITS = 40;
const MAX_VIEW_COLUMN = 9;

interface VersionChoice {
  kind: VersionSource;
  ref?: string;
  label: string;
  windowLabel?: string;
  detail?: string;
  /** Chronological position for commits; smaller means older. */
  commitSequence?: number;
}

interface VersionPickItem extends vscode.QuickPickItem {
  version?: VersionChoice;
}

/**
 * Lets the user pick multiple Git revisions of an Office file plus the local
 * working-tree/index content, then opens each version in its own editor group.
 */
export async function compareVersions(uri: vscode.Uri): Promise<void> {
  const locale = resolveLocale(vscode.env.language);
  const labels = getLabels(locale);
  const actualPath = actualFilePath(uri);
  if (!actualPath) {
    void vscode.window.showWarningMessage(labels.gitLocalOnly);
    return;
  }
  if (!getFormatForUri(vscode.Uri.file(actualPath))) {
    void vscode.window.showWarningMessage(labels.unsupportedFile);
    return;
  }

  let history;
  try {
    history = await listGitFileVersions(actualPath, MAX_COMMITS);
  } catch (error) {
    reportDiffError(error, labels);
    return;
  }

  const fileName = path.basename(actualPath);
  const hasCommits = history.commits.length > 0;
  const cleanHead =
    !history.hasLocalChanges &&
    history.headHash !== undefined &&
    history.commits[0]?.hash === history.headHash;
  const preferHistory = cleanHead && history.commits.length >= 2;
  const pickWorking = !preferHistory;
  const items: VersionPickItem[] = [];
  items.push({
    label: labels.versionLocalGroup,
    kind: vscode.QuickPickItemKind.Separator,
  });
  items.push({
    label: labels.versionWorkingTree,
    description: labels.versionWorkingTreeDetail,
    picked: pickWorking,
    version: {
      kind: 'working',
      label: labels.versionWorkingTree,
      detail: labels.versionWorkingTreeDetail,
    },
  });

  if (history.indexAvailable) {
    items.push({
      label: labels.versionIndex,
      description: labels.versionIndexDetail,
      picked: !hasCommits,
      version: {
        kind: 'index',
        label: labels.versionIndex,
        detail: labels.versionIndexDetail,
      },
    });
  }

  if (hasCommits) {
    items.push({
      label: labels.versionHistoryGroup,
      kind: vscode.QuickPickItemKind.Separator,
    });
    history.commits.forEach((commit, index) => {
      const subject = truncate(commit.subject, 160);
      const windowSubject = truncate(commit.subject, 60);
      items.push({
        label: `${commit.shortHash} · ${subject}`,
        description: `${commit.date} · ${commit.author}`,
        detail: `${commit.shortHash} · ${commit.date} · ${commit.author}\n${subject}`,
        picked: preferHistory ? index < 2 : index === 0,
        version: {
          kind: 'commit',
          ref: commit.hash,
          label: commit.shortHash,
          windowLabel: windowSubject
            ? `${commit.shortHash} · ${windowSubject}`
            : commit.shortHash,
          detail: `${commit.shortHash} · ${commit.date} · ${commit.author}\n${subject}`,
          commitSequence: history.commits.length - 1 - index,
        },
      });
    });
  }

  const available = items.filter((item) => item.version).length;
  if (available < 2) {
    void vscode.window.showInformationMessage(labels.versionNoHistory);
    return;
  }

  const picked = await vscode.window.showQuickPick(items, {
    title: `${labels.versionPickerTitle} — ${fileName}`,
    placeHolder: formatLabel(labels.versionPickerPlaceholder, {
      count: MAX_COMPARE_VERSIONS,
    }),
    canPickMany: true,
    matchOnDescription: true,
    matchOnDetail: true,
    ignoreFocusOut: true,
  });
  if (!picked) {
    return;
  }

  const selected = picked
    .map((item) => item.version)
    .filter((version): version is VersionChoice => version !== undefined)
    .sort(compareVersionChoices);

  if (selected.length < 2) {
    void vscode.window.showWarningMessage(labels.versionSelectTooFew);
    return;
  }
  if (selected.length > MAX_COMPARE_VERSIONS) {
    void vscode.window.showWarningMessage(
      formatLabel(labels.versionSelectTooMany, { count: MAX_COMPARE_VERSIONS }),
    );
    return;
  }

  const setId = randomBytes(8).toString('hex');
  const count = selected.length;
  const versionUris = selected.map((choice, index) =>
    createVersionUri({
      path: actualPath,
      name: fileName,
      kind: choice.kind,
      ref: choice.ref,
      label: choice.label,
      windowLabel: choice.windowLabel,
      detail: choice.detail,
      set: setId,
      order: index,
      count,
      base: index === 0,
    }),
  );

  const activeColumn = vscode.window.tabGroups.activeTabGroup?.viewColumn ?? 1;
  const startColumn =
    activeColumn + count - 1 <= MAX_VIEW_COLUMN
      ? activeColumn
      : Math.max(1, MAX_VIEW_COLUMN - count + 1);

  await vscode.window.withProgress(
    {
      location: vscode.ProgressLocation.Window,
      title: formatLabel(labels.versionOpening, { count }),
    },
    async () => {
      let firstFailure: unknown;
      for (let index = 0; index < versionUris.length; index += 1) {
        try {
          await vscode.commands.executeCommand(
            'vscode.openWith',
            versionUris[index],
            VIEW_TYPE,
            {
              viewColumn: startColumn + index,
              preview: false,
              preserveFocus: index > 0,
            },
          );
        } catch (error) {
          firstFailure ??= error;
        }
      }
      if (firstFailure !== undefined) {
        const message =
          firstFailure instanceof Error ? firstFailure.message : String(firstFailure);
        void vscode.window.showErrorMessage(
          formatLabel(labels.versionOpenFailed, { message }),
        );
      }
    },
  );
}

function actualFilePath(uri: vscode.Uri): string | undefined {
  if (uri.scheme === 'file') {
    return uri.fsPath;
  }
  return parseVersionUri(uri)?.path;
}

function compareVersionChoices(a: VersionChoice, b: VersionChoice): number {
  const lane = versionLane(a) - versionLane(b);
  if (lane !== 0) {
    return lane;
  }
  return (a.commitSequence ?? 0) - (b.commitSequence ?? 0);
}

function versionLane(version: VersionChoice): number {
  if (version.kind === 'commit') {
    return 0;
  }
  return version.kind === 'index' ? 1 : 2;
}

function truncate(value: string, maxLength: number): string {
  return value.length > maxLength
    ? `${value.slice(0, Math.max(1, maxLength - 1))}…`
    : value;
}
