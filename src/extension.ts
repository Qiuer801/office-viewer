import * as vscode from 'vscode';
import { compareWithGitHead } from './git/gitDiff';
import { GitDiffContentProvider, GIT_DIFF_SCHEME } from './git/gitDiffProvider';
import { NativeDiffCoordinator } from './git/nativeDiffCoordinator';
import { getFormatForUri, VIEW_TYPE } from './officeFormats';
import { OfficeEditorProvider } from './officeEditorProvider';
import { PreviewThemeController } from './previewTheme';
import { getLabels, resolveLocale } from './shared/labels';
import { compareVersions } from './versions/compareVersions';
import { MultiVersionCoordinator } from './versions/multiVersionCoordinator';
import { VersionFileSystemProvider } from './versions/versionFileSystemProvider';
import { VersionPasswordStore } from './versions/versionPasswordStore';
import { VERSION_SCHEME } from './versions/versionUri';

export function activate(context: vscode.ExtensionContext): void {
  const output = vscode.window.createOutputChannel('Office Viewer');
  context.subscriptions.push(output);
  const nativeDiffCoordinator = new NativeDiffCoordinator(output);
  context.subscriptions.push(nativeDiffCoordinator);
  const multiVersionCoordinator = new MultiVersionCoordinator(output);
  context.subscriptions.push(multiVersionCoordinator);
  const versionPasswordStore = new VersionPasswordStore();
  context.subscriptions.push(versionPasswordStore);
  const previewThemeController = new PreviewThemeController(context.globalState);
  context.subscriptions.push(previewThemeController);
  const versionFileSystemProvider = new VersionFileSystemProvider();
  context.subscriptions.push(
    vscode.workspace.registerFileSystemProvider(VERSION_SCHEME, versionFileSystemProvider, {
      isReadonly: true,
      isCaseSensitive: true,
    }),
    versionFileSystemProvider,
  );

  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider(
      VIEW_TYPE,
      new OfficeEditorProvider(
        context,
        output,
        nativeDiffCoordinator,
        multiVersionCoordinator,
        versionPasswordStore,
        previewThemeController,
      ),
      {
        webviewOptions: {
          retainContextWhenHidden: true,
        },
        supportsMultipleEditorsPerDocument: false,
      },
    ),
  );

  const gitDiffProvider = new GitDiffContentProvider();
  context.subscriptions.push(
    vscode.workspace.registerTextDocumentContentProvider(GIT_DIFF_SCHEME, gitDiffProvider),
  );
  context.subscriptions.push(
    vscode.commands.registerCommand(
      'officeViewer.openPreview',
      async (resource?: vscode.Uri) => {
        const labels = getLabels(resolveLocale(vscode.env.language));
        const uri = resolveTargetUri(resource);
        if (!uri) {
          void vscode.window.showWarningMessage(labels.noActiveOfficeFile);
          return;
        }
        if (uri.scheme !== 'file' || !getFormatForUri(uri)) {
          void vscode.window.showWarningMessage(labels.unsupportedFile);
          return;
        }
        await vscode.commands.executeCommand('vscode.openWith', uri, VIEW_TYPE);
      },
    ),
    vscode.commands.registerCommand(
      'officeViewer.openWithDefaultApp',
      async (resource?: vscode.Uri) => {
        const labels = getLabels(resolveLocale(vscode.env.language));
        const uri = resolveTargetUri(resource);
        if (!uri) {
          void vscode.window.showWarningMessage(labels.noActiveOfficeFile);
          return;
        }
        await vscode.env.openExternal(uri);
      },
    ),
    vscode.commands.registerCommand(
      'officeViewer.compareWithGitHead',
      async (resource?: vscode.Uri) => {
        const labels = getLabels(resolveLocale(vscode.env.language));
        const uri = resolveTargetUri(resource);
        if (!uri) {
          void vscode.window.showWarningMessage(labels.noActiveOfficeFile);
          return;
        }
        if (!getFormatForUri(uri)) {
          void vscode.window.showWarningMessage(labels.unsupportedFile);
          return;
        }
        await compareWithGitHead(uri, gitDiffProvider);
      },
    ),
    vscode.commands.registerCommand(
      'officeViewer.compareVersions',
      async (...args: unknown[]) => {
        const labels = getLabels(resolveLocale(vscode.env.language));
        const uri = resolveCommandTargetUri(args);
        if (!uri) {
          void vscode.window.showWarningMessage(labels.noActiveOfficeFile);
          return;
        }
        await compareVersions(uri);
      },
    ),
  );
}

export function deactivate(): void {
  // All resources are registered in the extension context.
}

function resolveTargetUri(resource?: vscode.Uri): vscode.Uri | undefined {
  if (resource instanceof vscode.Uri) {
    return resource;
  }

  const input = vscode.window.tabGroups?.activeTabGroup?.activeTab?.input;
  if (input instanceof vscode.TabInputCustom) {
    return input.uri;
  }
  if (input instanceof vscode.TabInputText) {
    return input.uri;
  }
  if (input instanceof vscode.TabInputTextDiff) {
    return input.modified;
  }

  return vscode.window.activeTextEditor?.document.uri;
}

/**
 * Context menus pass different shapes: Explorer/tab menus pass a Uri, while
 * Source Control resource menus pass SourceControlResourceState objects (which
 * may also arrive as a single array or as multiple arguments).
 */
function resolveCommandTargetUri(args: unknown[]): vscode.Uri | undefined {
  for (const arg of args) {
    const uri = extractCommandUri(arg);
    if (uri) {
      return uri;
    }
  }
  return resolveTargetUri();
}

function extractCommandUri(value: unknown): vscode.Uri | undefined {
  if (value instanceof vscode.Uri) {
    return value;
  }
  if (Array.isArray(value)) {
    for (const item of value) {
      const uri = extractCommandUri(item);
      if (uri) {
        return uri;
      }
    }
    return undefined;
  }
  if (value && typeof value === 'object') {
    const candidate = value as { resourceUri?: unknown; uri?: unknown };
    if (candidate.resourceUri instanceof vscode.Uri) {
      return candidate.resourceUri;
    }
    if (candidate.uri instanceof vscode.Uri) {
      return candidate.uri;
    }
  }
  return undefined;
}
