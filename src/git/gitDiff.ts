import * as path from 'path';
import * as vscode from 'vscode';
import { getFormatForUri, VIEW_TYPE } from '../officeFormats';
import { isEncryptedOfficeFile } from '../parsers/encryption';
import { formatLabel, getLabels, resolveLocale } from '../shared/labels';
import { GitDiffContentProvider } from './gitDiffProvider';
import {
  findGitRoot,
  readHeadVersion,
  toGitRelativePath,
} from './gitService';
import {
  prepareSemanticDiff,
  presentSemanticDiff,
  reportDiffError,
} from './semanticDiff';

/**
 * Compares the working tree version of an Office file with `HEAD` and opens
 * the result in VS Code's native diff editor.
 */
export async function compareWithGitHead(
  uri: vscode.Uri,
  provider: GitDiffContentProvider,
): Promise<void> {
  const locale = resolveLocale(vscode.env.language);
  const labels = getLabels(locale);

  if (uri.scheme !== 'file') {
    void vscode.window.showWarningMessage(labels.gitLocalOnly);
    return;
  }

  const format = getFormatForUri(uri);
  if (!format) {
    void vscode.window.showWarningMessage(labels.unsupportedFile);
    return;
  }

  await vscode.window.withProgress(
    {
      location: vscode.ProgressLocation.Window,
      title: labels.gitDiffProgress,
    },
    async () => {
      try {
        const fileName = path.basename(uri.fsPath);
        const root = await findGitRoot(uri.fsPath);
        const relativePath = toGitRelativePath(root, uri.fsPath);

        const [head, currentRaw] = await Promise.all([
          readHeadVersion(root, relativePath),
          vscode.workspace.fs.readFile(uri),
        ]);
        const currentBytes = Buffer.from(currentRaw);

        if (!head.exists) {
          void vscode.window.showInformationMessage(labels.gitDiffBaseMissing);
        }

        if (head.exists && head.bytes.equals(currentBytes)) {
          void vscode.window.showInformationMessage(labels.gitDiffNoChanges);
          return;
        }

        // In VS Code versions with custom-editor diff support, comparing the
        // real Git URI with the working file gives a rendered side-by-side
        // comparison instead of a text diff. Encrypted files and new files
        // use the semantic text fallback below so passwords and "all added"
        // comparisons are handled consistently.
        const canUseRenderedDiff =
          head.exists &&
          !isEncryptedOfficeFile(head.bytes) &&
          !isEncryptedOfficeFile(currentBytes);

        if (canUseRenderedDiff) {
          const headUri = toGitHeadUri(uri);
          if (headUri) {
            try {
              const activeGroup = vscode.window.tabGroups.activeTabGroup;
              const groupIndex =
                activeGroup && activeGroup.viewColumn > 0 ? activeGroup.viewColumn - 1 : undefined;
              await vscode.commands.executeCommand(
                '_workbench.diff',
                headUri,
                uri,
                formatLabel(labels.gitDiffTitle, { file: fileName }),
                [groupIndex, { override: VIEW_TYPE, pinned: false }],
              );
              return;
            } catch {
              // Fall back to the readable text comparison.
            }
          }
        }

        const prepared = await prepareSemanticDiff({
          fileName,
          format,
          originalBytes: head.exists ? head.bytes : Buffer.alloc(0),
          modifiedBytes: currentBytes,
          labels,
          locale,
          originalSideLabel: 'HEAD',
          modifiedSideLabel: labels.gitWorktreeSide,
        });

        if (prepared === 'identical') {
          void vscode.window.showInformationMessage(labels.gitDiffNoChanges);
          return;
        }

        await presentSemanticDiff(prepared, {
          fileName,
          title: formatLabel(labels.gitDiffTitle, { file: fileName }),
          provider,
          preview: true,
        });
      } catch (error) {
        reportDiffError(error, labels);
      }
    },
  );
}

function toGitHeadUri(uri: vscode.Uri): vscode.Uri {
  return uri.with({
    scheme: 'git',
    path: uri.path,
    query: JSON.stringify({ path: uri.fsPath, ref: 'HEAD' }),
  });
}
