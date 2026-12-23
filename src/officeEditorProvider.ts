import * as path from 'path';
import { randomBytes } from 'crypto';
import * as vscode from 'vscode';
import { readVersionedBytes } from './git/gitService';
import {
  NativeDiffCoordinator,
  NativeDiffRegistration,
} from './git/nativeDiffCoordinator';
import {
  MultiVersionCoordinator,
  MultiVersionRegistration,
} from './versions/multiVersionCoordinator';
import { getFormatForUri, isExcelFormat, isWordFormat } from './officeFormats';
import {
  ExcelWorkbook,
  createExcelWorkbook,
  isSafeExternalLink,
  SheetTooLargeError,
} from './parsers/excel';
import { decryptOfficeFile, isEncryptedOfficeFile } from './parsers/encryption';
import { parseDocx, parseLegacyDoc } from './parsers/word';
import { parseVersionUri, VersionUriData } from './versions/versionUri';
import { versionAccentForOrder } from './versions/versionAccent';
import { VersionPasswordStore } from './versions/versionPasswordStore';
import { formatLabel, getLabels, resolveLocale } from './shared/labels';
import { PreviewThemeController } from './previewTheme';
import {
  DiffSyncMessage,
  HostToWebviewMessage,
  Labels,
  Locale,
  NativeDiffPayload,
  OfficeFormat,
  OfficeInfo,
  WebviewToHostMessage,
} from './shared/types';

const MAX_PASSWORD_ATTEMPTS = 3;

export class OfficeDocument implements vscode.CustomDocument {
  constructor(
    readonly uri: vscode.Uri,
    readonly format: OfficeFormat,
  ) {}

  dispose(): void {
    // Nothing to release: file contents are read on demand by each editor view.
  }
}

export class OfficeEditorProvider
  implements vscode.CustomReadonlyEditorProvider<OfficeDocument>
{
  constructor(
    private readonly context: vscode.ExtensionContext,
    private readonly output: vscode.OutputChannel,
    private readonly diffCoordinator: NativeDiffCoordinator,
    private readonly multiVersionCoordinator: MultiVersionCoordinator,
    private readonly versionPasswordStore: VersionPasswordStore,
    private readonly previewTheme: PreviewThemeController,
  ) {}

  openCustomDocument(uri: vscode.Uri): OfficeDocument {
    const format = getFormatForUri(uri);
    if (!format) {
      throw new Error(`Unsupported office file: ${uri.fsPath}`);
    }
    return new OfficeDocument(uri, format);
  }

  resolveCustomEditor(
    document: OfficeDocument,
    webviewPanel: vscode.WebviewPanel,
    _token: vscode.CancellationToken,
  ): void {
    new PreviewSession(
      document,
      webviewPanel,
      this.context,
      this.output,
      this.diffCoordinator,
      this.multiVersionCoordinator,
      this.versionPasswordStore,
      this.previewTheme,
    );
  }
}

/**
 * A PreviewSession owns one webview. It reads the file, parses it lazily, and
 * forwards preview-ready payloads to the webview. A new session is created for
 * every editor tab; reloading simply bumps the generation counter so that any
 * in-flight parse results are discarded.
 */
class PreviewSession implements vscode.Disposable {
  private readonly disposables: vscode.Disposable[] = [];
  private disposed = false;
  private generation = 0;
  private locale: Locale;
  private labels: Labels;
  private workbook: ExcelWorkbook | undefined;
  private comparisonBytes: Buffer | undefined;
  private passwordCancellation: vscode.CancellationTokenSource | undefined;
  private readonly diffRegistration: NativeDiffRegistration;
  private readonly multiVersionRegistration: MultiVersionRegistration | undefined;
  private readonly version: VersionUriData | undefined;
  private readonly passwordKey: string | undefined;
  private contentLoaded = false;
  private nativeDiff: NativeDiffPayload | undefined;
  private readonly pendingDiffSync: DiffSyncMessage[] = [];

  constructor(
    private readonly document: OfficeDocument,
    private readonly panel: vscode.WebviewPanel,
    context: vscode.ExtensionContext,
    private readonly output: vscode.OutputChannel,
    diffCoordinator: NativeDiffCoordinator,
    multiVersionCoordinator: MultiVersionCoordinator,
    private readonly versionPasswordStore: VersionPasswordStore,
    private readonly previewTheme: PreviewThemeController,
  ) {
    this.locale = resolveLocale(vscode.env.language);
    this.labels = getLabels(this.locale);
    this.version = parseVersionUri(document.uri);
    this.passwordKey = this.version?.set ? `version:${this.version.set}` : undefined;
    if (this.passwordKey) {
      this.versionPasswordStore.retain(this.passwordKey);
    }

    const distRoot = vscode.Uri.joinPath(context.extensionUri, 'dist');
    panel.webview.options = {
      enableScripts: true,
      localResourceRoots: [distRoot],
    };

    this.disposables.push(
      this.previewTheme.subscribe((theme) => {
        void this.post({ type: 'theme', theme });
      }),
      panel.webview.onDidReceiveMessage(
        (message: unknown) => {
          void this.handleMessage(message);
        },
        undefined,
        this.disposables,
      ),
      panel.onDidDispose(() => this.dispose(), undefined, this.disposables),
    );

    panel.webview.html = renderWebviewHtml(
      panel.webview,
      context.extensionUri,
      this.locale,
      this.previewTheme.theme,
    );

    this.diffRegistration =
      typeof panel.viewColumn === 'number'
        ? diffCoordinator.register({
            uri: document.uri,
            format: document.format,
            viewColumn: panel.viewColumn,
            applyNativeDiff: (payload) => this.applyNativeDiff(payload),
            applyDiffSync: (payload) => this.applyDiffSync(payload),
            getComparisonBytes: () => this.comparisonBytes,
          })
        : { dispose() {}, relaySync() {}, refresh() {} };

    this.multiVersionRegistration = this.version?.set
      ? multiVersionCoordinator.register({
          uri: document.uri,
          format: document.format,
          setId: this.version.set,
          version: this.version,
          applyDiffSync: (payload) => this.applyDiffSync(payload),
          applyNativeDiff: (payload) => this.applyNativeDiff(payload),
          getComparisonBytes: () => this.comparisonBytes,
        })
      : undefined;
  }

  dispose(): void {
    if (this.disposed) {
      return;
    }
    this.disposed = true;
    this.generation += 1;
    this.cancelPasswordPrompt();
    this.diffRegistration.dispose();
    this.multiVersionRegistration?.dispose();
    this.comparisonBytes = undefined;
    if (this.passwordKey) {
      this.versionPasswordStore.release(this.passwordKey);
    }
    this.pendingDiffSync.length = 0;
    this.workbook = undefined;
    for (const disposable of this.disposables) {
      disposable.dispose();
    }
    this.disposables.length = 0;
  }

  private async handleMessage(raw: unknown): Promise<void> {
    if (this.disposed || !raw || typeof raw !== 'object') {
      return;
    }

    const message = raw as WebviewToHostMessage;
    switch (message.type) {
      case 'ready':
      case 'reload':
        await this.load();
        break;
      case 'getSheet':
        if (Number.isInteger(message.index)) {
          await this.sendSheet(message.index);
        }
        break;
      case 'openExternal':
        await this.openExternal(message.url);
        break;
      case 'openWithDefault':
        await this.openWithDefault();
        break;
      case 'copyText':
        if (typeof message.text === 'string') {
          try {
            await vscode.env.clipboard.writeText(message.text);
          } catch (error) {
            this.logError('Copy to clipboard failed', error);
          }
        }
        break;
      case 'setTheme':
        this.previewTheme.set(message.theme);
        break;
      case 'syncScroll':
      case 'syncSheet':
        this.diffRegistration.relaySync(message);
        this.multiVersionRegistration?.relaySync(message);
        break;
      default:
        break;
    }
  }

  private async load(): Promise<void> {
    this.cancelPasswordPrompt();
    const generation = ++this.generation;
    this.contentLoaded = false;
    this.workbook = undefined;
    this.locale = resolveLocale(vscode.env.language);
    this.labels = getLabels(this.locale);

    let bytes: Uint8Array;
    try {
      bytes = await readVersionedBytes(this.document.uri);
    } catch (error) {
      this.logError(`Failed to read ${this.document.uri.toString()}`, error);
      if (!this.isCurrent(generation)) {
        return;
      }
      await this.post({ type: 'meta', info: this.buildInfo(0) });
      await this.post({
        type: 'error',
        message: this.labels.readError,
        detail: errorMessage(error),
      });
      return;
    }

    if (!this.isCurrent(generation)) {
      return;
    }

    await this.post({ type: 'meta', info: this.buildInfo(bytes.byteLength) });

    if (bytes.byteLength === 0) {
      await this.post({ type: 'error', message: this.labels.emptyFile });
      return;
    }

    try {
      let content: Buffer = Buffer.from(bytes);
      let encrypted = false;

      if (isEncryptedOfficeFile(content)) {
        encrypted = true;
        const decrypted = await this.decryptWithPassword(content, generation);
        if (decrypted === undefined) {
          return;
        }
        content = decrypted;
      }

      if (!this.isCurrent(generation)) {
        return;
      }
      if (encrypted || this.multiVersionRegistration) {
        this.comparisonBytes = content;
        this.multiVersionRegistration?.refresh();
        this.diffRegistration.refresh();
      }

      if (isWordFormat(this.document.format)) {
        await this.loadWord(content, generation);
      } else if (isExcelFormat(this.document.format)) {
        await this.loadExcel(content, generation);
      }
    } catch (error) {
      this.logError(`Failed to parse ${this.document.uri.toString()}`, error);
      if (!this.isCurrent(generation)) {
        return;
      }
      const isWord = isWordFormat(this.document.format);
      await this.post({
        type: 'error',
        message: isWord ? this.labels.parseErrorWord : this.labels.parseErrorExcel,
        detail: errorMessage(error),
      });
    }
  }

  private async decryptWithPassword(
    buffer: Buffer,
    generation: number,
  ): Promise<Buffer | undefined> {
    let lastError: string | undefined;
    const triedPasswords = new Set<string>();
    let attempt = 1;

    const tryPassword = async (
      password: string,
      source: string,
    ): Promise<Buffer | undefined> => {
      try {
        const decrypted = await decryptOfficeFile(buffer, password);
        if (!this.isCurrent(generation)) {
          return undefined;
        }
        return decrypted;
      } catch (error) {
        lastError = errorMessage(error);
        this.output.appendLine(
          `[${new Date().toISOString()}] Password ${source} failed for ${this.document.uri.toString()}`,
        );
        return undefined;
      }
    };

    while (attempt <= MAX_PASSWORD_ATTEMPTS) {
      if (!this.isCurrent(generation)) {
        return undefined;
      }

      const shared = this.passwordKey
        ? this.versionPasswordStore.get(this.passwordKey)
        : undefined;
      if (shared !== undefined && !triedPasswords.has(shared)) {
        triedPasswords.add(shared);
        const decrypted = await tryPassword(shared, 'from the version set cache');
        if (!this.isCurrent(generation)) {
          return undefined;
        }
        if (decrypted !== undefined) {
          return decrypted;
        }
        continue;
      }

      const ask = () => this.promptForPassword(attempt);
      const password = this.passwordKey
        ? await this.versionPasswordStore.request(this.passwordKey, ask)
        : await ask();
      if (!this.isCurrent(generation)) {
        return undefined;
      }

      if (password === undefined) {
        await this.post({ type: 'error', message: this.labels.passwordCancelled });
        return undefined;
      }

      triedPasswords.add(password);
      const decrypted = await tryPassword(password, `attempt ${attempt}`);
      if (!this.isCurrent(generation)) {
        return undefined;
      }
      if (decrypted !== undefined) {
        if (this.passwordKey) {
          this.versionPasswordStore.set(this.passwordKey, password);
        }
        return decrypted;
      }
      attempt += 1;
    }

    if (!this.isCurrent(generation)) {
      return undefined;
    }

    await this.post({
      type: 'error',
      message: formatLabel(this.labels.passwordFailed, { attempts: MAX_PASSWORD_ATTEMPTS }),
      detail: lastError,
    });
    return undefined;
  }

  private async promptForPassword(attempt: number): Promise<string | undefined> {
    const cancellation = new vscode.CancellationTokenSource();
    this.passwordCancellation = cancellation;

    const prompt =
      attempt === 1
        ? formatLabel(this.labels.passwordPrompt, {
            file: this.version?.name ?? path.basename(this.document.uri.fsPath),
          })
        : this.labels.passwordRetryPrompt;

    try {
      return await vscode.window.showInputBox(
        {
          title: this.labels.passwordTitle,
          prompt,
          placeHolder: this.labels.passwordPlaceholder,
          password: true,
          ignoreFocusOut: true,
          validateInput: (value) => (value.length === 0 ? this.labels.passwordEmpty : undefined),
        },
        cancellation.token,
      );
    } finally {
      if (this.passwordCancellation === cancellation) {
        this.passwordCancellation = undefined;
      }
      cancellation.dispose();
    }
  }

  private cancelPasswordPrompt(): void {
    const cancellation = this.passwordCancellation;
    if (!cancellation) {
      return;
    }
    this.passwordCancellation = undefined;
    cancellation.cancel();
    cancellation.dispose();
  }

  private async loadWord(bytes: Buffer, generation: number): Promise<void> {
    let result;
    if (this.document.format === 'docx') {
      result = await parseDocx(bytes);
    } else {
      result = await parseLegacyDoc(bytes, this.labels.legacyDocNotice);
      if (!this.isCurrent(generation)) {
        return;
      }
      if (!result.html) {
        await this.post({
          type: 'error',
          message: this.labels.legacyDocEmpty,
        });
        return;
      }
    }

    if (!this.isCurrent(generation)) {
      return;
    }

    await this.post({
      type: 'word',
      html: result.html,
      notices: result.notices,
    });
    this.markContentLoaded();
  }

  private async loadExcel(bytes: Uint8Array, generation: number): Promise<void> {
    const workbook = createExcelWorkbook(bytes, this.locale);
    if (!this.isCurrent(generation)) {
      return;
    }

    this.workbook = workbook;
    await this.post({
      type: 'workbook',
      sheets: workbook.sheets,
      notices: [],
    });
    this.markContentLoaded();
  }

  private markContentLoaded(): void {
    this.contentLoaded = true;
    if (this.nativeDiff) {
      void this.post(this.nativeDiff);
    }
    while (this.pendingDiffSync.length > 0) {
      const payload = this.pendingDiffSync.shift();
      if (payload) {
        void this.post(payload);
      }
    }
  }

  private applyNativeDiff(payload: NativeDiffPayload): void {
    this.nativeDiff = payload;
    if (this.contentLoaded) {
      void this.post(payload);
    }
  }

  private applyDiffSync(payload: DiffSyncMessage): void {
    if (this.contentLoaded) {
      void this.post(payload);
      return;
    }
    if (this.pendingDiffSync.length >= 20) {
      const oldestScroll = this.pendingDiffSync.findIndex(
        (entry) => entry.type === 'syncScroll',
      );
      if (oldestScroll >= 0) {
        this.pendingDiffSync.splice(oldestScroll, 1);
      } else {
        this.pendingDiffSync.shift();
      }
    }
    this.pendingDiffSync.push(payload);
  }

  private async sendSheet(index: number): Promise<void> {
    const workbook = this.workbook;
    if (!workbook) {
      return;
    }
    const generation = this.generation;

    try {
      const data = workbook.getSheetData(index);
      if (!this.isCurrent(generation)) {
        return;
      }
      await this.post({ type: 'sheet', index, data });
    } catch (error) {
      if (!this.isCurrent(generation)) {
        return;
      }
      if (error instanceof SheetTooLargeError) {
        await this.post({
          type: 'sheetError',
          index,
          message: workbook.formatTooLargeMessage(error),
        });
        return;
      }

      this.logError(`Failed to read worksheet ${index}`, error);
      await this.post({
        type: 'sheetError',
        index,
        message: errorMessage(error),
      });
    }
  }

  private async openExternal(rawUrl: unknown): Promise<void> {
    if (typeof rawUrl !== 'string' || !isSafeExternalLink(rawUrl)) {
      void vscode.window.showWarningMessage(this.labels.openExternalFailed);
      return;
    }
    try {
      await vscode.env.openExternal(vscode.Uri.parse(rawUrl, true));
    } catch (error) {
      this.logError('Failed to open external link', error);
      void vscode.window.showWarningMessage(this.labels.openExternalFailed);
    }
  }

  private async openWithDefault(): Promise<void> {
    try {
      await vscode.env.openExternal(this.document.uri);
    } catch (error) {
      this.logError('Failed to open file with the default application', error);
      void vscode.window.showErrorMessage(
        formatLabel(this.labels.openExternalFailed, {}),
      );
    }
  }

  private buildInfo(size: number): OfficeInfo {
    const format = this.document.format;
    return {
      fileName: this.version?.name ?? path.basename(this.document.uri.fsPath),
      format,
      kind: isWordFormat(format) ? 'word' : 'excel',
      size,
      locale: this.locale,
      labels: this.labels,
      canOpenWithDefault: this.document.uri.scheme === 'file',
      versionLabel: this.version
        ? this.version.base
          ? `${this.labels.versionBase} · ${this.version.label}`
          : this.version.label
        : undefined,
      versionDetail: this.version?.detail,
      versionAccent: this.version
        ? versionAccentForOrder(this.version.order)
        : undefined,
      theme: this.previewTheme.theme,
    };
  }

  private isCurrent(generation: number): boolean {
    return !this.disposed && generation === this.generation;
  }

  private async post(message: HostToWebviewMessage): Promise<void> {
    if (this.disposed) {
      return;
    }
    try {
      await this.panel.webview.postMessage(message);
    } catch (error) {
      this.logError('Failed to post message to webview', error);
    }
  }

  private logError(message: string, error: unknown): void {
    const detail = error instanceof Error ? (error.stack ?? error.message) : String(error);
    this.output.appendLine(`[${new Date().toISOString()}] ${message}`);
    this.output.appendLine(detail);
  }
}

function renderWebviewHtml(
  webview: vscode.Webview,
  extensionUri: vscode.Uri,
  locale: Locale,
  theme: 'light' | 'dark',
): string {
  const distRoot = vscode.Uri.joinPath(extensionUri, 'dist');
  const scriptUri = webview.asWebviewUri(vscode.Uri.joinPath(distRoot, 'webview.js'));
  const styleUri = webview.asWebviewUri(vscode.Uri.joinPath(distRoot, 'webview.css'));
  const nonce = randomBytes(16).toString('base64');

  const contentSecurityPolicy = [
    "default-src 'none'",
    `img-src ${webview.cspSource} data: blob:`,
    `style-src ${webview.cspSource} 'unsafe-inline'`,
    `font-src ${webview.cspSource} data:`,
    `script-src 'nonce-${nonce}'`,
  ].join('; ');

  return `<!DOCTYPE html>
<html lang="${locale === 'zh' ? 'zh-CN' : 'en'}">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta http-equiv="Content-Security-Policy" content="${contentSecurityPolicy}">
  <title>Office Preview</title>
  <link rel="stylesheet" href="${styleUri.toString()}">
</head>
<body data-preview-theme="${theme}">
  <div id="app">
    <div class="boot-screen">
      <span class="spinner" aria-hidden="true"></span>
    </div>
  </div>
  <script nonce="${nonce}" src="${scriptUri.toString()}"></script>
</body>
</html>`;
}

function errorMessage(error: unknown): string {
  if (error instanceof Error) {
    return error.message;
  }
  return String(error);
}
