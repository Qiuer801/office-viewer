import * as vscode from 'vscode';
import { buildOfficeDiffText } from '../diff/officeDiffText';
import { decryptOfficeFile, isEncryptedOfficeFile } from '../parsers/encryption';
import { formatLabel } from '../shared/labels';
import { Labels, Locale, OfficeFormat } from '../shared/types';
import { GitDiffContentProvider, GIT_DIFF_SCHEME } from './gitDiffProvider';
import {
  GitCommandError,
  GitNotFoundError,
  NoGitHeadError,
  NotGitRepositoryError,
} from './gitService';

const MAX_PASSWORD_ATTEMPTS = 3;

let diffSequence = 0;

export class UserFacingError extends Error {
  constructor(
    message: string,
    readonly severity: 'warning' | 'error',
  ) {
    super(message);
    this.name = 'UserFacingError';
  }
}

interface DecryptedSide {
  bytes: Buffer;
  password?: string;
}

export interface SemanticDiffInput {
  fileName: string;
  format: OfficeFormat;
  originalBytes: Buffer;
  modifiedBytes: Buffer;
  labels: Labels;
  locale: Locale;
  originalSideLabel: string;
  modifiedSideLabel: string;
}

export interface PreparedSemanticDiff {
  leftText: string;
  rightText: string;
}

export interface PresentDiffOptions {
  fileName: string;
  title: string;
  provider: GitDiffContentProvider;
  viewColumn?: number;
  preview?: boolean;
  preserveFocus?: boolean;
}

/**
 * Prepares the two semantic text documents used for a comparison. Returns
 * `'identical'` when the normalized content did not change.
 */
export async function prepareSemanticDiff(
  input: SemanticDiffInput,
): Promise<PreparedSemanticDiff | 'identical'> {
  if (input.originalBytes.equals(input.modifiedBytes)) {
    return 'identical';
  }

  let baseBytes: Buffer = input.originalBytes;
  let knownPassword: string | undefined;

  if (baseBytes.length > 0) {
    const base = await decryptForDiff(
      baseBytes,
      input.fileName,
      input.originalSideLabel,
      input.labels,
    );
    baseBytes = base.bytes;
    knownPassword = base.password;
  }

  const modified = await decryptForDiff(
    input.modifiedBytes,
    input.fileName,
    input.modifiedSideLabel,
    input.labels,
    knownPassword,
  );

  const [leftText, rightText] = await Promise.all([
    buildOfficeDiffText(baseBytes, input.format, input.locale, input.labels),
    buildOfficeDiffText(modified.bytes, input.format, input.locale, input.labels),
  ]);

  if (leftText === rightText) {
    return 'identical';
  }

  return { leftText, rightText };
}

export async function presentSemanticDiff(
  prepared: PreparedSemanticDiff,
  options: PresentDiffOptions,
): Promise<void> {
  const id = `${Date.now().toString(36)}-${(diffSequence += 1).toString(36)}`;
  const left = makeDiffUri('ORIGINAL', options.fileName, id);
  const right = makeDiffUri('MODIFIED', options.fileName, id);

  options.provider.set(left, prepared.leftText);
  options.provider.set(right, prepared.rightText);

  const commandOptions: Record<string, unknown> = {
    preview: options.preview ?? true,
  };
  if (options.viewColumn !== undefined) {
    commandOptions.viewColumn = options.viewColumn;
  }
  if (options.preserveFocus !== undefined) {
    commandOptions.preserveFocus = options.preserveFocus;
  }

  await vscode.commands.executeCommand(
    'vscode.diff',
    left,
    right,
    options.title,
    commandOptions,
  );
}

export function reportDiffError(error: unknown, labels: Labels): void {
  if (error instanceof UserFacingError) {
    if (error.severity === 'error') {
      void vscode.window.showErrorMessage(error.message);
    } else {
      void vscode.window.showWarningMessage(error.message);
    }
    return;
  }

  if (error instanceof GitNotFoundError) {
    void vscode.window.showWarningMessage(labels.gitNotFound);
    return;
  }
  if (error instanceof NotGitRepositoryError) {
    void vscode.window.showWarningMessage(labels.gitNotRepository);
    return;
  }
  if (error instanceof NoGitHeadError) {
    void vscode.window.showWarningMessage(labels.gitNoHead);
    return;
  }
  if (error instanceof GitCommandError) {
    void vscode.window.showErrorMessage(
      formatLabel(labels.gitDiffFailed, { message: error.message }),
    );
    return;
  }

  const message = error instanceof Error ? error.message : String(error);
  void vscode.window.showErrorMessage(labels.gitDiffFailed.replace('{message}', message));
}

function makeDiffUri(side: 'ORIGINAL' | 'MODIFIED', fileName: string, id: string): vscode.Uri {
  return vscode.Uri.parse(
    `${GIT_DIFF_SCHEME}:/${side}/${encodeURIComponent(fileName)}.txt?id=${id}`,
  );
}

async function decryptForDiff(
  buffer: Buffer,
  fileName: string,
  sideLabel: string,
  labels: Labels,
  rememberedPassword?: string,
): Promise<DecryptedSide> {
  if (buffer.length === 0 || !isEncryptedOfficeFile(buffer)) {
    return { bytes: buffer };
  }

  // Both sides are often protected by the same password; retry the first
  // side's password silently before asking the user again.
  if (rememberedPassword !== undefined) {
    try {
      return {
        bytes: await decryptOfficeFile(buffer, rememberedPassword),
        password: rememberedPassword,
      };
    } catch {
      // Fall through to an interactive prompt.
    }
  }

  for (let attempt = 1; attempt <= MAX_PASSWORD_ATTEMPTS; attempt += 1) {
    const prompt =
      attempt === 1
        ? formatLabel(labels.gitDiffPasswordPrompt, {
            file: `${fileName} · ${sideLabel}`,
          })
        : labels.passwordRetryPrompt;

    const password = await vscode.window.showInputBox({
      title: labels.passwordTitle,
      prompt,
      placeHolder: labels.passwordPlaceholder,
      password: true,
      ignoreFocusOut: true,
      validateInput: (value) => (value.length === 0 ? labels.passwordEmpty : undefined),
    });

    if (password === undefined) {
      throw new UserFacingError(labels.passwordCancelled, 'warning');
    }

    try {
      return {
        bytes: await decryptOfficeFile(buffer, password),
        password,
      };
    } catch {
      // Wrong password or unsupported encryption; ask again up to the limit.
    }
  }

  throw new UserFacingError(
    formatLabel(labels.passwordFailed, { attempts: MAX_PASSWORD_ATTEMPTS }),
    'error',
  );
}
