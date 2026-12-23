/*
 * Exercises the bundled extension host code (dist/extension.js) with a small
 * mock of the VS Code API. This covers activation, custom editor registration,
 * commands, the webview message protocol, and error handling without needing
 * an editor window.
 */
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const Module = require('node:module');

const root = path.resolve(__dirname, '..');
const sample = (name) => path.join(root, 'sample', name);
const tempDir = path.join(__dirname, '.tmp-host');
fs.mkdirSync(tempDir, { recursive: true });

const warnings = [];
const errors = [];
const openedExternal = [];
const clipboardWrites = [];
const executedCommands = [];
const outputLines = [];
const registeredCommands = new Map();
const customEditorRegistrations = [];
const disposables = [];
const inputBoxQueue = [];
const inputBoxCalls = [];
const infoMessages = [];
const progressCalls = [];
const contentProviders = new Map();
const fileSystemProviders = new Map();
const quickPickQueue = [];
const quickPickCalls = [];
const colorThemeListeners = new Set();
const globalStateStore = new Map();

class Uri {
  constructor(scheme, fsPath, raw, query = '') {
    this.scheme = scheme;
    this.fsPath = fsPath;
    this.path = fsPath.replace(/\\/g, '/');
    this.raw = raw;
    this.query = query;
  }

  static file(fsPath) {
    return new Uri('file', fsPath);
  }

  static joinPath(base, ...segments) {
    return new Uri(base.scheme, path.join(base.fsPath, ...segments), base.raw);
  }

  static from(components) {
    const scheme = components.scheme ?? 'file';
    const uriPath = components.path ?? '';
    const query = components.query ?? '';
    const raw = `${scheme}:${uriPath}${query ? `?${query}` : ''}`;
    return new Uri(scheme, uriPath.replace(/\//g, path.sep), raw, query);
  }

  static parse(value) {
    const url = new URL(value);
    return new Uri(url.protocol.replace(/:$/, ''), url.pathname, value, url.search.slice(1));
  }

  with(change) {
    const scheme = change.scheme ?? this.scheme;
    const nextPath = change.path ?? this.path;
    const query = change.query ?? this.query;
    const raw = `${scheme}://${nextPath}${query ? `?${query}` : ''}`;
    return new Uri(scheme, nextPath.replace(/\//g, path.sep), raw, query);
  }

  toString() {
    return this.raw ?? `file:///${this.path}`;
  }
}

class EventEmitter {
  constructor() {
    const listeners = new Set();
    this.event = (listener) => {
      listeners.add(listener);
      return {
        dispose() {
          listeners.delete(listener);
        },
      };
    };
    this.fire = (value) => {
      for (const listener of listeners) {
        listener(value);
      }
    };
    this.dispose = () => {
      listeners.clear();
    };
  }
}

class FileSystemError extends Error {
  static FileNotFound(messageOrUri) {
    return new FileSystemError(`FileNotFound: ${messageOrUri}`);
  }

  static FileNotADirectory(messageOrUri) {
    return new FileSystemError(`FileNotADirectory: ${messageOrUri}`);
  }

  static NoPermissions(messageOrUri) {
    return new FileSystemError(`NoPermissions: ${messageOrUri}`);
  }
}

class TabInputCustom {
  constructor(uri) {
    this.uri = uri;
    this.viewType = 'officeViewer.preview';
  }
}

class TabInputText {
  constructor(uri) {
    this.uri = uri;
  }
}

class TabInputTextDiff {
  constructor(original, modified) {
    this.original = original;
    this.modified = modified;
  }
}

class CancellationTokenSource {
  constructor() {
    const source = this;
    this.token = {
      isCancellationRequested: false,
      onCancellationRequested() {
        return { dispose() {} };
      },
    };
    this.cancelled = false;
    this.source = source;
  }

  cancel() {
    this.cancelled = true;
    this.token.isCancellationRequested = true;
  }

  dispose() {}
}

const tabGroupsHarness = createTabGroupsApi();

const mockVscode = {
  Uri,
  TabInputCustom,
  TabInputText,
  TabInputTextDiff,
  CancellationTokenSource,
  EventEmitter,
  FileSystemError,
  FileType: {
    Unknown: 0,
    File: 1,
    Directory: 2,
    SymbolicLink: 64,
  },
  QuickPickItemKind: {
    Separator: -1,
    Default: 0,
  },
  extensions: {
    getExtension() {
      return undefined;
    },
  },
  ProgressLocation: {
    SourceControl: 1,
    Window: 10,
    Notification: 15,
  },
  env: {
    language: 'zh-cn',
    async openExternal(uri) {
      openedExternal.push(uri);
      return true;
    },
    clipboard: {
      async writeText(text) {
        clipboardWrites.push(text);
      },
    },
  },
  window: {
    createOutputChannel() {
      return {
        appendLine(line) {
          outputLines.push(line);
        },
        dispose() {},
      };
    },
    registerCustomEditorProvider(viewType, provider, options) {
      customEditorRegistrations.push({ viewType, provider, options });
      return { dispose() {} };
    },
    showWarningMessage(message) {
      warnings.push(message);
      return Promise.resolve(undefined);
    },
    showErrorMessage(message) {
      errors.push(message);
      return Promise.resolve(undefined);
    },
    showInformationMessage(message) {
      infoMessages.push(message);
      return Promise.resolve(undefined);
    },
    withProgress(options, task) {
      progressCalls.push(options);
      return Promise.resolve(
        task(
          { report() {} },
          {
            isCancellationRequested: false,
            onCancellationRequested() {
              return { dispose() {} };
            },
          },
        ),
      );
    },
    async showInputBox(options, token) {
      inputBoxCalls.push({ options, token });
      const next = inputBoxQueue.shift();
      if (token?.isCancellationRequested) {
        return undefined;
      }
      if (typeof next === 'function') {
        return next(token);
      }
      return next;
    },
    async showQuickPick(items, options) {
      quickPickCalls.push({ items, options });
      const next = quickPickQueue.shift();
      if (typeof next === 'function') {
        return next(items, options);
      }
      return next;
    },
    activeColorTheme: { kind: 2 },
    onDidChangeActiveColorTheme(listener) {
      colorThemeListeners.add(listener);
      return {
        dispose() {
          colorThemeListeners.delete(listener);
        },
      };
    },
    activeTextEditor: undefined,
    tabGroups: tabGroupsHarness.api,
  },
  commands: {
    registerCommand(command, callback) {
      registeredCommands.set(command, callback);
      return { dispose() {} };
    },
    async executeCommand(...args) {
      executedCommands.push(args);
      return undefined;
    },
  },
  workspace: {
    getConfiguration() {
      return {
        get() {
          return undefined;
        },
        async update() {
          return undefined;
        },
      };
    },
    registerTextDocumentContentProvider(scheme, provider) {
      contentProviders.set(scheme, provider);
      return { dispose() {} };
    },
    registerFileSystemProvider(scheme, provider, options) {
      fileSystemProviders.set(scheme, { provider, options });
      return { dispose() {} };
    },
    fs: {
      async readFile(uri) {
        const registration = fileSystemProviders.get(uri.scheme);
        if (registration) {
          return registration.provider.readFile(uri);
        }
        return fs.promises.readFile(uri.fsPath);
      },
    },
  },
};

function createTabGroupsApi() {
  const state = {
    groups: [],
    tabListeners: new Set(),
    groupListeners: new Set(),
  };
  const group = {
    viewColumn: 1,
    isActive: true,
    tabs: [],
    activeTab: {
      label: '',
      input: undefined,
      isPreview: true,
      isActive: true,
      group: null,
    },
  };
  group.activeTab.group = group;
  state.groups.push(group);

  const fireTabs = () => {
    for (const listener of [...state.tabListeners]) {
      listener({ opened: [], closed: [], changed: [] });
    }
  };
  const fireGroups = () => {
    for (const listener of [...state.groupListeners]) {
      listener();
    }
  };

  const api = {
    get all() {
      return state.groups;
    },
    get activeTabGroup() {
      return state.groups.find((item) => item.isActive) ?? state.groups[0];
    },
    onDidChangeTabs(listener) {
      state.tabListeners.add(listener);
      return {
        dispose() {
          state.tabListeners.delete(listener);
        },
      };
    },
    onDidChangeTabGroups(listener) {
      state.groupListeners.add(listener);
      return {
        dispose() {
          state.groupListeners.delete(listener);
        },
      };
    },
    async close(tab) {
      let removed = false;
      for (const item of state.groups) {
        const index = item.tabs.indexOf(tab);
        if (index >= 0) {
          item.tabs.splice(index, 1);
          removed = true;
          if (item.activeTab === tab) {
            item.activeTab =
              item.tabs[item.tabs.length - 1] ?? {
                label: '',
                input: undefined,
                isPreview: true,
                isActive: true,
                group: item,
              };
          }
        }
      }
      if (removed) {
        fireTabs();
        fireGroups();
      }
      return removed;
    },
  };

  return {
    api,
    state,
    group,
    fireTabs,
    fireGroups,
  };
}

const originalLoad = Module._load;
Module._load = function (request, parent, isMain) {
  if (request === 'vscode') {
    return mockVscode;
  }
  return originalLoad.call(this, request, parent, isMain);
};

const extension = require(path.join(root, 'dist', 'extension.js'));

const context = {
  extensionUri: Uri.file(root),
  subscriptions: disposables,
  globalState: {
    get(key, defaultValue) {
      return globalStateStore.has(key) ? globalStateStore.get(key) : defaultValue;
    },
    async update(key, value) {
      globalStateStore.set(key, value);
    },
  },
};

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function waitFor(predicate, description, timeout = 10000) {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    if (predicate()) {
      return;
    }
    await sleep(15);
  }
  throw new Error(`Timed out waiting for ${description}`);
}

function makeWebviewUri(uri) {
  return new Uri('https', `/webview-resource/${encodeURIComponent(uri.fsPath)}`, `https://webview.test${uri.path}`);
}

function createPanel() {
  const webview = {
    options: undefined,
    html: '',
    cspSource: 'https://webview.test',
    posted: [],
    handler: undefined,
    onDidReceiveMessage(handler) {
      this.handler = handler;
      return { dispose() {} };
    },
    asWebviewUri: makeWebviewUri,
    postMessage(message) {
      this.posted.push(message);
      return Promise.resolve(true);
    },
  };

  let disposeHandler;
  return {
    webview,
    viewColumn: 1,
    onDidDispose(handler) {
      disposeHandler = handler;
      return { dispose() {} };
    },
    dispose() {
      disposeHandler?.();
    },
    emit(message) {
      return webview.handler?.(message);
    },
  };
}

async function openSession(uri) {
  const registration = customEditorRegistrations[0];
  const provider = registration.provider;
  const document = provider.openCustomDocument(uri);
  const panel = createPanel();
  provider.resolveCustomEditor(document, panel, {
    isCancellationRequested: false,
    onCancellationRequested() {
      return { dispose() {} };
    },
  });
  return { document, panel };
}

function typesOf(messages) {
  return messages.map((message) => message.type);
}

async function testActivation() {
  assert.equal(typeof extension.activate, 'function');
  extension.activate(context);
  assert.equal(customEditorRegistrations.length, 1);
  const registration = customEditorRegistrations[0];
  assert.equal(registration.viewType, 'officeViewer.preview');
  assert.equal(registration.options.webviewOptions.retainContextWhenHidden, true);
  assert.equal(registration.options.supportsMultipleEditorsPerDocument, false);
  assert.ok(registeredCommands.has('officeViewer.openPreview'));
  assert.ok(registeredCommands.has('officeViewer.openWithDefaultApp'));
  assert.ok(registeredCommands.has('officeViewer.compareWithGitHead'));
  assert.ok(registeredCommands.has('officeViewer.compareVersions'));
  assert.ok(contentProviders.has('office-git-diff'));
  assert.ok(fileSystemProviders.has('office-viewer-version'));
  console.log('✓ Extension activation and registration');
}

async function testPreviewTheme() {
  const first = await openSession(Uri.file(sample('demo.docx')));
  first.panel.emit({ type: 'ready' });
  await waitFor(
    () => first.panel.webview.posted.some((message) => message.type === 'meta'),
    'first theme meta',
  );
  const firstMeta = first.panel.webview.posted.find((message) => message.type === 'meta');
  assert.equal(firstMeta.info.theme, 'dark', 'the preview should start with the host theme');

  for (const listener of colorThemeListeners) {
    listener({ kind: 1 });
  }
  await waitFor(
    () =>
      first.panel.webview.posted.some(
        (message) => message.type === 'theme' && message.theme === 'light',
      ),
    'host color theme update',
  );

  const second = await openSession(Uri.file(sample('demo.xlsx')));
  second.panel.emit({ type: 'ready' });
  await waitFor(
    () => second.panel.webview.posted.some((message) => message.type === 'meta'),
    'second theme meta',
  );
  const secondMeta = second.panel.webview.posted.find((message) => message.type === 'meta');
  assert.equal(secondMeta.info.theme, 'light', 'a new preview should inherit the host theme');

  second.panel.emit({ type: 'setTheme', theme: 'dark' });
  await waitFor(
    () =>
      [first, second].every((session) =>
        session.panel.webview.posted.some(
          (message) => message.type === 'theme' && message.theme === 'dark',
        ),
      ),
    'manual theme broadcast',
  );
  assert.equal(globalStateStore.get('officeViewer.previewTheme'), 'dark');
  const themeMessages = [first, second].map(
    (session) =>
      session.panel.webview.posted.filter((message) => message.type === 'theme').length,
  );

  for (const listener of colorThemeListeners) {
    listener({ kind: 1 });
  }
  await sleep(150);
  const laterThemeMessages = [first, second].map(
    (session) =>
      session.panel.webview.posted.filter((message) => message.type === 'theme').length,
  );
  assert.deepEqual(
    laterThemeMessages,
    themeMessages,
    'an explicit theme choice should keep following the host from overriding it',
  );

  first.panel.dispose();
  second.panel.dispose();
  console.log('✓ Global black/white preview theme');
}

async function testCommands() {
  const preview = registeredCommands.get('officeViewer.openPreview');
  const external = registeredCommands.get('officeViewer.openWithDefaultApp');

  const docxUri = Uri.file(sample('demo.docx'));
  mockVscode.window.tabGroups.activeTabGroup.activeTab.input = new TabInputCustom(docxUri);
  await preview(undefined);
  assert.equal(executedCommands.length, 1);
  assert.equal(executedCommands[0][0], 'vscode.openWith');
  assert.equal(executedCommands[0][1], docxUri);
  assert.equal(executedCommands[0][2], 'officeViewer.preview');

  await external(docxUri);
  assert.ok(openedExternal.includes(docxUri));

  warnings.length = 0;
  await preview(Uri.file(path.join(tempDir, 'not-office.txt')));
  assert.equal(warnings.length, 1);
  assert.match(warnings[0], /不支持的文件类型/);

  mockVscode.window.tabGroups.activeTabGroup.activeTab.input = undefined;
  await preview(undefined);
  assert.match(warnings[warnings.length - 1], /请先在资源管理器中选中/);
  console.log('✓ Commands');
}

async function testDocx() {
  const uri = Uri.file(sample('demo.docx'));
  const { panel } = await openSession(uri);

  assert.ok(panel.webview.options.enableScripts);
  assert.equal(panel.webview.options.localResourceRoots.length, 1);
  assert.match(panel.webview.options.localResourceRoots[0].fsPath, /dist$/);
  assert.match(panel.webview.html, /Content-Security-Policy/);
  assert.match(panel.webview.html, /default-src 'none'/);
  assert.match(panel.webview.html, /script-src 'nonce-[A-Za-z0-9+/=]+'/);
  assert.match(panel.webview.html, /style-src https:\/\/webview\.test 'unsafe-inline'/);
  assert.match(panel.webview.html, /img-src https:\/\/webview\.test data: blob:/);
  assert.doesNotMatch(panel.webview.html, /unsafe-eval/);
  const nonce = /script-src 'nonce-([^']+)'/.exec(panel.webview.html)?.[1];
  assert.ok(nonce);
  assert.ok(panel.webview.html.includes(`nonce="${nonce}"`));
  assert.match(panel.webview.html, /src="https:\/\/webview\.test.*webview\.js"/);
  assert.match(panel.webview.html, /href="https:\/\/webview\.test.*webview\.css"/);

  panel.emit({ type: 'ready' });
  await waitFor(() => panel.webview.posted.length >= 2, 'word payload');
  assert.deepEqual(typesOf(panel.webview.posted.slice(0, 2)), ['meta', 'word']);
  const [meta, word] = panel.webview.posted;
  assert.equal(meta.info.kind, 'word');
  assert.equal(meta.info.fileName, 'demo.docx');
  assert.equal(meta.info.format, 'docx');
  assert.equal(meta.info.locale, 'zh');
  assert.ok(meta.info.size > 1000);
  assert.equal(meta.info.labels.readOnly, '只读预览');
  assert.match(word.html, /<h1[^>]*>Office Viewer 示例文档<\/h1>/);
  assert.match(word.html, /<table>/);
  assert.match(word.html, /data:image\/png;base64,/);
  assert.deepEqual(word.notices, []);

  // External link validation and forwarding.
  const externalBefore = openedExternal.length;
  panel.emit({ type: 'openExternal', url: 'https://example.com/office-viewer' });
  await waitFor(() => openedExternal.length === externalBefore + 1, 'external link');
  assert.equal(openedExternal.at(-1).toString(), 'https://example.com/office-viewer');
  warnings.length = 0;
  panel.emit({ type: 'openExternal', url: 'javascript:alert(1)' });
  panel.emit({ type: 'openExternal', url: 'file:///C:/Windows/System32/calc.exe' });
  await sleep(80);
  assert.equal(openedExternal.length, externalBefore + 1);
  assert.equal(warnings.length, 2);

  panel.emit({ type: 'openWithDefault' });
  await waitFor(() => openedExternal.includes(uri), 'open with default');

  panel.emit({ type: 'copyText', text: '复制内容' });
  await waitFor(() => clipboardWrites.includes('复制内容'), 'clipboard write');

  // Reload produces a fresh parse.
  const countBeforeReload = panel.webview.posted.length;
  panel.emit({ type: 'reload' });
  await waitFor(() => panel.webview.posted.length >= countBeforeReload + 2, 'word reload');
  assert.deepEqual(
    typesOf(panel.webview.posted.slice(countBeforeReload, countBeforeReload + 2)),
    ['meta', 'word'],
  );
  assert.ok(panel.webview.posted.at(-1).html.includes('Office Viewer'));

  // Disposed panels ignore later messages.
  panel.dispose();
  const countAfterDispose = panel.webview.posted.length;
  panel.emit({ type: 'ready' });
  await sleep(100);
  assert.equal(panel.webview.posted.length, countAfterDispose);
  console.log('✓ Word session, CSP, messages, reload, disposal');
}

async function testLegacyDoc() {
  const uri = Uri.file(path.join(__dirname, 'fixtures', 'legacy-sample.doc'));
  const { panel } = await openSession(uri);
  panel.emit({ type: 'ready' });
  await waitFor(() => panel.webview.posted.length >= 2, 'legacy doc payload');
  const [meta, word] = panel.webview.posted;
  assert.equal(meta.info.format, 'doc');
  assert.match(word.html, /Hello World/);
  assert.equal(word.notices.length, 1);
  assert.match(word.notices[0], /旧版 \.doc/);
  panel.dispose();
  console.log('✓ Legacy .doc session');
}

async function testExcel() {
  const uri = Uri.file(sample('demo.xlsx'));
  const { panel } = await openSession(uri);
  panel.emit({ type: 'ready' });
  await waitFor(() => panel.webview.posted.length >= 2, 'workbook payload');
  const [meta, workbook] = panel.webview.posted;
  assert.equal(meta.info.kind, 'excel');
  assert.equal(meta.info.format, 'xlsx');
  assert.deepEqual(
    workbook.sheets.map((sheet) => sheet.name),
    ['销售概览', '函数示例', '空表'],
  );
  assert.deepEqual(workbook.notices, []);

  const requestSheet = async (index) => {
    const before = panel.webview.posted.length;
    panel.emit({ type: 'getSheet', index });
    await waitFor(() => panel.webview.posted.length > before, `sheet ${index}`);
    return panel.webview.posted.at(-1);
  };

  const overview = await requestSheet(0);
  assert.equal(overview.type, 'sheet');
  assert.equal(overview.index, 0);
  assert.equal(overview.data.name, '销售概览');
  assert.equal(overview.data.rowCount, 25);
  assert.equal(overview.data.colCount, 7);
  assert.equal(overview.data.colWidths.length, 7);
  assert.ok(overview.data.merges.some((merge) => merge.r === 0 && merge.cs === 7));
  const formulaRow = overview.data.rows.find((row) => row.r === 3);
  assert.equal(formulaRow.cells[4].f, 'C4*D4');
  assert.equal(formulaRow.cells[4].v, '51,072.00');
  assert.equal(formulaRow.cells[5].t, 'd');
  const siteRow = overview.data.rows.find((row) => row.cells[0]?.v === '公司官网');
  assert.equal(siteRow.cells[0].l, 'https://example.com/office-viewer');

  const functions = await requestSheet(1);
  assert.equal(functions.type, 'sheet');
  assert.ok(functions.data.merges.some((merge) => merge.r === 7 && merge.c === 1 && merge.rs === 2));

  const empty = await requestSheet(3);
  assert.equal(empty.type, 'sheet');
  assert.equal(empty.data.rowCount, 0);

  const missing = await requestSheet(99);
  assert.equal(missing.type, 'sheetError');
  assert.equal(missing.index, 99);
  panel.dispose();

  // Oversized sheet error.
  const largeUri = Uri.file(sample('large.xlsx'));
  const large = await openSession(largeUri);
  large.panel.emit({ type: 'ready' });
  await waitFor(() => large.panel.webview.posted.length >= 2, 'large workbook');
  const before = large.panel.webview.posted.length;
  large.panel.emit({ type: 'getSheet', index: 0 });
  await waitFor(() => large.panel.webview.posted.length > before, 'large sheet error');
  const largeSheet = large.panel.webview.posted.at(-1);
  assert.equal(largeSheet.type, 'sheetError');
  assert.match(largeSheet.message, /200,000/);
  assert.match(largeSheet.message, /超限工作表/);
  large.panel.dispose();

  // Legacy .xls workbook.
  const xlsUri = Uri.file(sample('legacy.xls'));
  const xls = await openSession(xlsUri);
  xls.panel.emit({ type: 'ready' });
  await waitFor(() => xls.panel.webview.posted.length >= 2, 'legacy xls workbook');
  const xlsBefore = xls.panel.webview.posted.length;
  xls.panel.emit({ type: 'getSheet', index: 0 });
  await waitFor(() => xls.panel.webview.posted.length > xlsBefore, 'legacy xls sheet');
  assert.equal(xls.panel.webview.posted.at(-1).data.rows[2].cells[2].v, '1200');
  xls.panel.dispose();
  console.log('✓ Excel sessions, lazy sheets, oversized sheet and .xls');
}

async function testEncrypted() {
  // The fixtures are generated by test/fixtures/make_encrypted.cjs with this password.
  const password = 'office-demo';
  const encryptedXlsx = path.join(__dirname, 'fixtures', 'demo-encrypted.xlsx');
  assert.ok(fs.existsSync(encryptedXlsx), 'missing encrypted test fixture');

  inputBoxCalls.length = 0;
  inputBoxQueue.length = 0;
  inputBoxQueue.push('not-the-password', password);

  const excel = await openSession(Uri.file(encryptedXlsx));
  excel.panel.emit({ type: 'ready' });
  await waitFor(() => excel.panel.webview.posted.length >= 2, 'decrypted workbook', 20000);
  assert.equal(inputBoxCalls.length, 2);
  assert.equal(inputBoxCalls[0].options.password, true);
  assert.equal(inputBoxCalls[0].options.ignoreFocusOut, true);
  assert.match(inputBoxCalls[0].options.prompt, /demo-encrypted\.xlsx/);
  assert.equal(inputBoxCalls[1].options.prompt, '密码不正确，请重试。');
  assert.equal(inputBoxCalls[0].options.validateInput(''), '密码不能为空');
  assert.equal(inputBoxCalls[0].options.validateInput('x'), undefined);
  assert.equal(excel.panel.webview.posted[0].type, 'meta');
  assert.equal(excel.panel.webview.posted[1].type, 'workbook');
  assert.deepEqual(
    excel.panel.webview.posted[1].sheets.map((sheet) => sheet.name),
    ['销售概览', '函数示例', '空表'],
  );
  const before = excel.panel.webview.posted.length;
  excel.panel.emit({ type: 'getSheet', index: 0 });
  await waitFor(() => excel.panel.webview.posted.length > before, 'decrypted sheet');
  const sheet = excel.panel.webview.posted.at(-1);
  assert.equal(sheet.type, 'sheet');
  assert.equal(sheet.data.rowCount, 25);
  assert.equal(sheet.data.rows.find((row) => row.r === 3).cells[4].v, '51,072.00');
  excel.panel.dispose();

  // Encrypted Word documents use the same password flow.
  inputBoxCalls.length = 0;
  inputBoxQueue.length = 0;
  inputBoxQueue.push(password);
  const docx = await openSession(
    Uri.file(path.join(__dirname, 'fixtures', 'demo-encrypted.docx')),
  );
  docx.panel.emit({ type: 'ready' });
  await waitFor(() => docx.panel.webview.posted.length >= 2, 'decrypted docx');
  assert.equal(docx.panel.webview.posted[0].type, 'meta');
  assert.equal(docx.panel.webview.posted[1].type, 'word');
  assert.match(docx.panel.webview.posted[1].html, /Office Viewer 示例文档/);
  docx.panel.dispose();

  // Cancelling the input box produces a clear error state instead of parsing.
  inputBoxCalls.length = 0;
  inputBoxQueue.length = 0;
  inputBoxQueue.push(undefined);
  const cancelled = await openSession(Uri.file(encryptedXlsx));
  cancelled.panel.emit({ type: 'ready' });
  await waitFor(() => cancelled.panel.webview.posted.length >= 2, 'cancelled password');
  assert.equal(cancelled.panel.webview.posted[1].type, 'error');
  assert.match(cancelled.panel.webview.posted[1].message, /已取消输入密码/);
  cancelled.panel.dispose();

  // Three bad attempts end with an error.
  inputBoxCalls.length = 0;
  inputBoxQueue.length = 0;
  inputBoxQueue.push('bad-1', 'bad-2', 'bad-3');
  const failed = await openSession(Uri.file(encryptedXlsx));
  failed.panel.emit({ type: 'ready' });
  await waitFor(() => failed.panel.webview.posted.length >= 2, 'failed password', 20000);
  assert.equal(inputBoxCalls.length, 3);
  assert.equal(failed.panel.webview.posted[1].type, 'error');
  assert.match(failed.panel.webview.posted[1].message, /已尝试 3 次/);
  failed.panel.dispose();
  console.log('✓ Encrypted Excel and Word files');
}

function runGit(cwd, args) {
  return execFileSync('git', args, {
    cwd,
    encoding: 'utf8',
    stdio: ['ignore', 'pipe', 'pipe'],
  }).trim();
}

function prepareGitRepo() {
  const repo = path.join(tempDir, 'git-repo');
  fs.rmSync(repo, { recursive: true, force: true });
  fs.mkdirSync(repo, { recursive: true });

  for (const name of ['demo.xlsx', 'demo.docx']) {
    fs.copyFileSync(sample(name), path.join(repo, name));
  }
  fs.copyFileSync(sample('demo.xlsx'), path.join(repo, 'same.xlsx'));

  runGit(repo, ['init', '-q']);
  runGit(repo, ['config', 'user.name', 'Office Viewer Tests']);
  runGit(repo, ['config', 'user.email', 'office-viewer-tests@example.com']);
  runGit(repo, ['config', 'core.autocrlf', 'false']);
  runGit(repo, ['add', '.']);
  runGit(repo, ['commit', '-q', '-m', 'initial']);

  fs.copyFileSync(sample('demo-v2.xlsx'), path.join(repo, 'demo.xlsx'));
  fs.copyFileSync(sample('demo-v2.docx'), path.join(repo, 'demo.docx'));
  fs.copyFileSync(sample('demo.xlsx'), path.join(repo, 'untracked.xlsx'));
  return repo;
}

async function getDiffContent(provider, uri) {
  return await provider.provideTextDocumentContent(uri, {
    isCancellationRequested: false,
    onCancellationRequested() {
      return { dispose() {} };
    },
  });
}

function latestDiffCall() {
  return executedCommands.filter((args) => args[0] === 'vscode.diff').at(-1);
}

function latestNativeDiffCall() {
  return executedCommands.filter((args) => args[0] === '_workbench.diff').at(-1);
}

async function testGitDiff() {
  const repo = prepareGitRepo();
  const provider = contentProviders.get('office-git-diff');
  const compare = registeredCommands.get('officeViewer.compareWithGitHead');
  const token = {
    isCancellationRequested: false,
    onCancellationRequested() {
      return { dispose() {} };
    },
  };

  // Excel: working tree vs HEAD.
  executedCommands.length = 0;
  infoMessages.length = 0;
  warnings.length = 0;
  errors.length = 0;
  const excelUri = Uri.file(path.join(repo, 'demo.xlsx'));
  await compare(excelUri);
  assert.ok(progressCalls.some((call) => /Git HEAD/.test(call.title)));
  const excelDiff = latestNativeDiffCall();
  assert.ok(excelDiff, 'expected rendered diff for Excel');
  assert.equal(excelDiff[1].scheme, 'git');
  assert.deepEqual(JSON.parse(excelDiff[1].query), {
    path: excelUri.fsPath,
    ref: 'HEAD',
  });
  assert.equal(excelDiff[2], excelUri);
  assert.match(excelDiff[3], /demo\.xlsx.*Git HEAD/);
  assert.equal(
    excelDiff[4][0],
    mockVscode.window.tabGroups.activeTabGroup.viewColumn - 1,
  );
  assert.equal(excelDiff[4][1].override, 'officeViewer.preview');
  assert.equal(excelDiff[4][1].pinned, false);
  assert.equal(latestDiffCall(), undefined, 'rendered path should not open a text diff');
  assert.equal(warnings.length, 0);
  assert.equal(errors.length, 0);

  // Word: working tree vs HEAD.
  executedCommands.length = 0;
  const wordUri = Uri.file(path.join(repo, 'demo.docx'));
  await compare(wordUri);
  const wordDiff = latestNativeDiffCall();
  assert.ok(wordDiff, 'expected rendered diff for Word');
  assert.equal(wordDiff[1].scheme, 'git');
  assert.equal(wordDiff[2], wordUri);
  assert.match(wordDiff[3], /demo\.docx.*Git HEAD/);
  assert.equal(latestDiffCall(), undefined, 'rendered path should not open a text diff');

  // The left side of rendered comparisons is a Git revision. Its content must
  // be read as a raw blob, not through `git show --textconv`.
  const headRepo = path.join(tempDir, 'git-head-preview');
  fs.rmSync(headRepo, { recursive: true, force: true });
  fs.mkdirSync(headRepo, { recursive: true });
  fs.copyFileSync(sample('demo.docx'), path.join(headRepo, 'demo.docx'));
  const lfsContent = fs.readFileSync(sample('demo-v2.docx'));
  const lfsOid = crypto.createHash('sha256').update(lfsContent).digest('hex');
  fs.writeFileSync(
    path.join(headRepo, 'lfs.docx'),
    `version https://git-lfs.github.com/spec/v1\noid sha256:${lfsOid}\nsize ${lfsContent.length}\n`,
  );
  fs.writeFileSync(path.join(headRepo, '.gitattributes'), '*.docx diff=astextplain\n');
  runGit(headRepo, ['init', '-q']);
  runGit(headRepo, ['config', 'user.name', 'Office Viewer Tests']);
  runGit(headRepo, ['config', 'user.email', 'office-viewer-tests@example.com']);
  runGit(headRepo, ['add', '.']);
  runGit(headRepo, ['commit', '-q', '-m', 'initial']);
  const lfsObjectDir = path.join(
    headRepo,
    '.git',
    'lfs',
    'objects',
    lfsOid.slice(0, 2),
    lfsOid.slice(2, 4),
  );
  fs.mkdirSync(lfsObjectDir, { recursive: true });
  fs.writeFileSync(path.join(lfsObjectDir, lfsOid), lfsContent);
  const headFileUri = Uri.file(path.join(headRepo, 'demo.docx'));
  const headUri = headFileUri.with({
    scheme: 'git',
    path: headFileUri.path,
    query: JSON.stringify({ path: headFileUri.fsPath, ref: '~' }),
  });
  const previousTab = mockVscode.window.tabGroups.activeTabGroup.activeTab;
  mockVscode.window.tabGroups.activeTabGroup.activeTab = {
    label: '',
    input: undefined,
    isPreview: true,
    isActive: true,
    group: mockVscode.window.tabGroups.activeTabGroup,
  };
  const headSession = await openSession(headUri);
  headSession.panel.emit({ type: 'ready' });
  await waitFor(
    () => headSession.panel.webview.posted.some((message) => message.type === 'word'),
    'Git revision preview',
    10000,
  );
  const headMeta = headSession.panel.webview.posted.find((message) => message.type === 'meta');
  const headWord = headSession.panel.webview.posted.find((message) => message.type === 'word');
  assert.equal(headMeta.info.canOpenWithDefault, false);
  assert.match(headWord.html, /Office Viewer 示例文档/);
  assert.doesNotMatch(headWord.html, /v2 修订/);
  headSession.panel.dispose();

  // Git LFS pointers resolve through objects already cached locally.
  const lfsFileUri = Uri.file(path.join(headRepo, 'lfs.docx'));
  const lfsUri = lfsFileUri.with({
    scheme: 'git',
    path: lfsFileUri.path,
    query: JSON.stringify({ path: lfsFileUri.fsPath, ref: '~' }),
  });
  const lfsSession = await openSession(lfsUri);
  lfsSession.panel.emit({ type: 'ready' });
  await waitFor(
    () => lfsSession.panel.webview.posted.some((message) => message.type === 'word'),
    'Git LFS revision preview',
    10000,
  );
  const lfsWord = lfsSession.panel.webview.posted.find((message) => message.type === 'word');
  assert.match(lfsWord.html, /Office Viewer 示例文档（v2 修订）/);
  lfsSession.panel.dispose();
  mockVscode.window.tabGroups.activeTabGroup.activeTab = previousTab;

  // Unchanged tracked file.
  executedCommands.length = 0;
  infoMessages.length = 0;
  await compare(Uri.file(path.join(repo, 'same.xlsx')));
  assert.equal(latestDiffCall(), undefined);
  assert.equal(latestNativeDiffCall(), undefined);
  assert.ok(infoMessages.some((message) => /没有可显示的 Office 内容差异/.test(message)));

  // Untracked file: an empty left side and an informational message.
  executedCommands.length = 0;
  infoMessages.length = 0;
  await compare(Uri.file(path.join(repo, 'untracked.xlsx')));
  const untrackedDiff = latestDiffCall();
  assert.ok(untrackedDiff, 'expected vscode.diff for untracked file');
  assert.equal(latestNativeDiffCall(), undefined);
  assert.match(infoMessages.join('\n'), /Git HEAD 中还没有这个文件/);
  assert.equal(await getDiffContent(provider, untrackedDiff[1]), '');
  assert.match(await getDiffContent(provider, untrackedDiff[2]), /销售概览/);

  // Repository without commits.
  const emptyRepo = path.join(tempDir, 'git-empty');
  fs.rmSync(emptyRepo, { recursive: true, force: true });
  fs.mkdirSync(emptyRepo, { recursive: true });
  runGit(emptyRepo, ['init', '-q']);
  fs.copyFileSync(sample('demo.xlsx'), path.join(emptyRepo, 'demo.xlsx'));
  warnings.length = 0;
  await compare(Uri.file(path.join(emptyRepo, 'demo.xlsx')));
  assert.ok(warnings.some((message) => /还没有任何提交/.test(message)));

  // File outside any repository.
  const outsideDir = fs.mkdtempSync(path.join(os.tmpdir(), 'office-viewer-no-repo-'));
  try {
    fs.copyFileSync(sample('demo.xlsx'), path.join(outsideDir, 'demo.xlsx'));
    warnings.length = 0;
    await compare(Uri.file(path.join(outsideDir, 'demo.xlsx')));
    assert.ok(warnings.some((message) => /不在 Git 仓库中/.test(message)));
  } finally {
    fs.rmSync(outsideDir, { recursive: true, force: true });
  }

  // Encrypted diff: the first password is reused for the other side.
  const encryptedRepo = path.join(tempDir, 'git-encrypted');
  fs.rmSync(encryptedRepo, { recursive: true, force: true });
  fs.mkdirSync(encryptedRepo, { recursive: true });
  fs.copyFileSync(
    path.join(__dirname, 'fixtures', 'demo-encrypted.xlsx'),
    path.join(encryptedRepo, 'secure.xlsx'),
  );
  runGit(encryptedRepo, ['init', '-q']);
  runGit(encryptedRepo, ['config', 'user.name', 'Office Viewer Tests']);
  runGit(encryptedRepo, ['config', 'user.email', 'office-viewer-tests@example.com']);
  runGit(encryptedRepo, ['add', '.']);
  runGit(encryptedRepo, ['commit', '-q', '-m', 'encrypted']);
  const encryptedV2 = path.join(__dirname, 'fixtures', 'demo-encrypted-v2.xlsx');
  assert.ok(fs.existsSync(encryptedV2), 'missing encrypted v2 fixture');
  fs.copyFileSync(encryptedV2, path.join(encryptedRepo, 'secure.xlsx'));
  inputBoxQueue.length = 0;
  inputBoxCalls.length = 0;
  inputBoxQueue.push('office-demo');
  executedCommands.length = 0;
  errors.length = 0;
  warnings.length = 0;
  await compare(Uri.file(path.join(encryptedRepo, 'secure.xlsx')));
  const encryptedDiff = latestDiffCall();
  assert.ok(encryptedDiff, 'expected vscode.diff for encrypted workbook');
  assert.equal(latestNativeDiffCall(), undefined);
  assert.equal(inputBoxCalls.length, 1, 'same password should be reused for both sides');
  assert.match(inputBoxCalls[0].options.prompt, /secure\.xlsx · HEAD/);
  assert.match(
    await getDiffContent(provider, encryptedDiff[1]),
    /^A1 \| 2026 年第三季度销售概览$/m,
  );
  assert.match(
    await getDiffContent(provider, encryptedDiff[2]),
    /^A1 \| 2026 年第三季度销售概览（v2 修订）$/m,
  );

  // Encrypted cancellation leaves an actionable warning.
  inputBoxQueue.length = 0;
  inputBoxCalls.length = 0;
  inputBoxQueue.push(undefined);
  executedCommands.length = 0;
  warnings.length = 0;
  await compare(Uri.file(path.join(encryptedRepo, 'secure.xlsx')));
  assert.equal(latestDiffCall(), undefined);
  assert.ok(warnings.some((message) => /已取消输入密码/.test(message)));

  console.log('✓ Git diff command and encrypted diff');
}

async function testNativeCustomDiff() {
  const provider = customEditorRegistrations[0].provider;
  const group = tabGroupsHarness.group;
  const previous = group.activeTab;
  const resolve = (uri) => {
    const document = provider.openCustomDocument(uri);
    const panel = createPanel();
    provider.resolveCustomEditor(document, panel, {
      isCancellationRequested: false,
      onCancellationRequested() {
        return { dispose() {} };
      },
    });
    return panel;
  };

  // Word comparison.
  group.activeTab = {
    label: 'demo.docx ↔ demo-v2.docx',
    input: undefined,
    isPreview: true,
    isActive: true,
    group,
  };
  const wordOriginal = resolve(Uri.file(sample('demo.docx')));
  const wordModified = resolve(Uri.file(sample('demo-v2.docx')));
  wordOriginal.emit({ type: 'ready' });
  wordModified.emit({ type: 'ready' });
  await waitFor(
    () =>
      wordOriginal.webview.posted.some((message) => message.type === 'nativeDiff') &&
      wordModified.webview.posted.some((message) => message.type === 'nativeDiff'),
    'native Word diff payloads',
    15000,
  );
  const wordOriginalDiff = wordOriginal.webview.posted.find(
    (message) => message.type === 'nativeDiff',
  );
  const wordModifiedDiff = wordModified.webview.posted.find(
    (message) => message.type === 'nativeDiff',
  );
  assert.equal(wordOriginalDiff.kind, 'word');
  assert.equal(wordOriginalDiff.side, 'original');
  assert.equal(wordOriginalDiff.total, 2);
  assert.equal(wordOriginalDiff.blockCount, 17);
  assert.equal(wordModifiedDiff.side, 'modified');
  assert.equal(wordModifiedDiff.total, 2);
  assert.equal(wordModifiedDiff.blockCount, 18);
  assert.deepEqual(
    typesOf(wordOriginal.webview.posted).slice(0, 3),
    ['meta', 'word', 'nativeDiff'],
  );
  const wordScroll = {
    type: 'syncScroll',
    kind: 'word',
    top: 420,
    left: 0,
    ratioTop: 0.42,
    ratioLeft: 0,
  };
  wordOriginal.emit(wordScroll);
  await waitFor(
    () => wordModified.webview.posted.some((message) => message.type === 'syncScroll'),
    'Word scroll relay',
  );
  assert.deepEqual(
    wordModified.webview.posted.find((message) => message.type === 'syncScroll'),
    wordScroll,
  );
  assert.equal(
    wordOriginal.webview.posted.some((message) => message.type === 'syncScroll'),
    false,
    'scroll state must not be echoed back to its sender',
  );

  // Excel comparison.
  group.activeTab = {
    label: 'demo.xlsx ↔ demo-v2.xlsx',
    input: undefined,
    isPreview: true,
    isActive: true,
    group,
  };
  const excelOriginal = resolve(Uri.file(sample('demo.xlsx')));
  const excelModified = resolve(Uri.file(sample('demo-v2.xlsx')));
  excelOriginal.emit({ type: 'ready' });
  excelModified.emit({ type: 'ready' });
  await waitFor(
    () =>
      excelOriginal.webview.posted.some((message) => message.type === 'nativeDiff') &&
      excelModified.webview.posted.some((message) => message.type === 'nativeDiff'),
    'native Excel diff payloads',
    15000,
  );
  const excelOriginalDiff = excelOriginal.webview.posted.find(
    (message) => message.type === 'nativeDiff',
  );
  const excelModifiedDiff = excelModified.webview.posted.find(
    (message) => message.type === 'nativeDiff',
  );
  assert.equal(excelOriginalDiff.kind, 'excel');
  assert.equal(excelOriginalDiff.side, 'original');
  assert.equal(excelOriginalDiff.total, 2);
  assert.equal(excelModifiedDiff.side, 'modified');
  assert.equal(excelModifiedDiff.total, 2);
  const overviewModified = excelModifiedDiff.sheets.find((sheet) => sheet.name === '销售概览');
  assert.ok(
    overviewModified.cells.some(
      (cell) => cell.r === 0 && cell.c === 0 && cell.kind === 'changed',
    ),
  );
  assert.ok(
    overviewModified.cells.some(
      (cell) => cell.r === 25 && cell.c === 0 && cell.kind === 'added',
    ),
  );
  assert.deepEqual(
    typesOf(excelModified.webview.posted).slice(0, 3),
    ['meta', 'workbook', 'nativeDiff'],
  );
  const excelScroll = {
    type: 'syncScroll',
    kind: 'excel',
    top: 700,
    left: 20,
    ratioTop: 0.2,
    ratioLeft: 0.1,
    sheetName: '销售概览',
  };
  excelModified.emit(excelScroll);
  await waitFor(
    () =>
      excelOriginal.webview.posted.some(
        (message) => message.type === 'syncScroll' && message.top === 700,
      ),
    'Excel scroll relay',
  );
  assert.deepEqual(
    excelOriginal.webview.posted.find((message) => message.type === 'syncScroll'),
    excelScroll,
  );
  const excelSheet = {
    type: 'syncSheet',
    kind: 'excel',
    sheetName: '销售概览',
  };
  excelOriginal.emit(excelSheet);
  await waitFor(
    () => excelModified.webview.posted.some((message) => message.type === 'syncSheet'),
    'Excel sheet relay',
  );
  assert.deepEqual(
    excelModified.webview.posted.find((message) => message.type === 'syncSheet'),
    excelSheet,
  );

  // Encrypted Excel files become comparable after each preview session has
  // decrypted its own side. Style-only changes must still be highlighted.
  group.activeTab = {
    label:
      'excel-style-base-encrypted.xlsx ↔ excel-style-changed-encrypted.xlsx',
    input: undefined,
    isPreview: true,
    isActive: true,
    group,
  };
  inputBoxCalls.length = 0;
  inputBoxQueue.length = 0;
  inputBoxQueue.push('office-demo', 'office-demo');
  const encryptedBase = resolve(
    Uri.file(
      path.join(__dirname, 'fixtures', 'excel-style-base-encrypted.xlsx'),
    ),
  );
  const encryptedChanged = resolve(
    Uri.file(
      path.join(__dirname, 'fixtures', 'excel-style-changed-encrypted.xlsx'),
    ),
  );
  encryptedBase.emit({ type: 'ready' });
  encryptedChanged.emit({ type: 'ready' });
  await waitFor(
    () =>
      encryptedBase.webview.posted.some((message) => message.type === 'nativeDiff') &&
      encryptedChanged.webview.posted.some((message) => message.type === 'nativeDiff'),
    'native encrypted Excel diff payloads',
    20000,
  );
  const encryptedBaseDiff = encryptedBase.webview.posted.find(
    (message) => message.type === 'nativeDiff',
  );
  const encryptedChangedDiff = encryptedChanged.webview.posted.find(
    (message) => message.type === 'nativeDiff',
  );
  assert.equal(inputBoxCalls.length, 2);
  assert.equal(encryptedBaseDiff.kind, 'excel');
  assert.equal(encryptedBaseDiff.side, 'original');
  assert.equal(encryptedBaseDiff.total, 9);
  assert.equal(encryptedChangedDiff.kind, 'excel');
  assert.equal(encryptedChangedDiff.side, 'modified');
  assert.equal(encryptedChangedDiff.total, 9);
  const encryptedStyleSheet = encryptedChangedDiff.sheets.find(
    (sheet) => sheet.name === '样式对比',
  );
  assert.ok(encryptedStyleSheet);
  assert.ok(
    encryptedStyleSheet.cells.some(
      (cell) => cell.r === 0 && cell.c === 0 && cell.kind === 'changed',
    ),
  );
  assert.ok(
    encryptedStyleSheet.cells.some(
      (cell) => cell.r === 1 && cell.c === 2 && cell.kind === 'changed',
    ),
  );
  encryptedBase.dispose();
  encryptedChanged.dispose();

  wordOriginal.dispose();
  wordModified.dispose();
  excelOriginal.dispose();
  excelModified.dispose();
  group.activeTab = previous;
  console.log('✓ Native custom editor diff pairing, highlighting and synchronized scrolling');
}

async function testMultiVersionCompare() {
  const repo = path.join(tempDir, 'git-versions');
  fs.rmSync(repo, { recursive: true, force: true });
  fs.mkdirSync(repo, { recursive: true });
  fs.copyFileSync(sample('demo.docx'), path.join(repo, 'demo.docx'));
  runGit(repo, ['init', '-q']);
  runGit(repo, ['config', 'user.name', 'Office Viewer Tests']);
  runGit(repo, ['config', 'user.email', 'office-viewer-tests@example.com']);
  runGit(repo, ['add', '.']);
  runGit(repo, ['commit', '-q', '-m', 'version 1']);
  fs.copyFileSync(sample('demo-v2.docx'), path.join(repo, 'demo.docx'));
  runGit(repo, ['add', '.']);
  runGit(repo, ['commit', '-q', '-m', 'version 2']);

  const command = registeredCommands.get('officeViewer.compareVersions');
  assert.ok(command, 'multi-version command should be registered');
  quickPickQueue.length = 0;
  quickPickCalls.length = 0;
  quickPickQueue.push((items) => items.filter((item) => item.version));
  executedCommands.length = 0;
  warnings.length = 0;
  errors.length = 0;

  await command(Uri.file(path.join(repo, 'demo.docx')));

  assert.equal(quickPickCalls.length, 1, 'expected one version picker');
  const pickItems = quickPickCalls[0].items;
  const versionItems = pickItems.filter((item) => item.version);
  assert.equal(versionItems.length, 4, 'working + index + two commits');
  assert.equal(versionItems.filter((item) => item.picked).length, 2);
  assert.deepEqual(
    versionItems
      .filter((item) => item.picked)
      .map((item) => item.version.kind),
    ['commit', 'commit'],
    'a clean working tree should default to the two newest commits',
  );

  const openCalls = executedCommands.filter((args) => args[0] === 'vscode.openWith');
  assert.equal(openCalls.length, 4);
  assert.deepEqual(
    openCalls.map((args) => args[3].viewColumn),
    [1, 2, 3, 4],
  );
  assert.deepEqual(
    openCalls.map((args) => args[3].preserveFocus),
    [false, true, true, true],
  );
  const versionUris = openCalls.map((args) => args[1]);
  for (const uri of versionUris) {
    assert.equal(uri.scheme, 'office-viewer-version');
  }
  const versionData = versionUris.map((uri) => JSON.parse(uri.query));
  assert.deepEqual(versionData.map((data) => data.base), [true, false, false, false]);
  assert.deepEqual(versionData.map((data) => data.order), [0, 1, 2, 3]);
  assert.equal(versionData[0].kind, 'commit');
  assert.equal(versionData[1].kind, 'commit');
  assert.equal(versionData[2].kind, 'index');
  assert.equal(versionData[3].kind, 'working');
  assert.equal(versionData[0].count, 4);
  assert.equal(versionData[0].name, 'demo.docx');
  assert.equal(versionData[0].set, versionData[3].set);
  assert.match(versionData[0].label, /^[0-9a-f]{7,}$/);
  assert.match(versionData[0].windowLabel, /^[0-9a-f]{7,} · version 1$/);
  assert.match(versionData[1].windowLabel, /^[0-9a-f]{7,} · version 2$/);
  assert.match(versionUris[0].path, /version 1/);
  assert.equal(versionData[2].windowLabel, undefined);
  assert.equal(versionData[3].windowLabel, undefined);

  // Simulate VS Code opening the four version editors and verify the
  // coordinator's base comparison and synchronized scrolling.
  const provider = customEditorRegistrations[0].provider;
  const group = tabGroupsHarness.group;
  const previousTab = group.activeTab;
  group.activeTab = {
    label: '',
    input: undefined,
    isPreview: false,
    isActive: true,
    group,
  };
  const panels = versionUris.map((uri) => {
    const document = provider.openCustomDocument(uri);
    const panel = createPanel();
    provider.resolveCustomEditor(document, panel, {
      isCancellationRequested: false,
      onCancellationRequested() {
        return { dispose() {} };
      },
    });
    return panel;
  });
  try {
    for (const panel of panels) {
      panel.emit({ type: 'ready' });
    }
    await waitFor(
      () => panels.every((panel) => panel.webview.posted.some((message) => message.type === 'word')),
      'multi-version previews',
      15000,
    );
    await waitFor(
      () =>
        panels
          .slice(1)
          .every((panel) => panel.webview.posted.some((message) => message.type === 'nativeDiff')),
      'multi-version base differences',
      15000,
    );

    const metas = panels.map((panel) =>
      panel.webview.posted.find((message) => message.type === 'meta'),
    );
    assert.match(metas[0].info.versionLabel, /^基准 · /);
    for (const meta of metas.slice(1)) {
      assert.doesNotMatch(meta.info.versionLabel, /^基准/);
      assert.equal(meta.info.fileName, 'demo.docx');
    }
    const versionAccents = metas.map((meta) => meta.info.versionAccent);
    for (const accent of versionAccents) {
      assert.match(accent, /^#[0-9a-f]{6}$/i);
    }
    assert.equal(new Set(versionAccents).size, 4, 'each version should have its own accent');
    assert.equal(
      panels[0].webview.posted.some((message) => message.type === 'nativeDiff'),
      false,
      'the base version should not be marked as a changed version',
    );
    for (const panel of panels.slice(1)) {
      const diff = panel.webview.posted.find((message) => message.type === 'nativeDiff');
      assert.equal(diff.kind, 'word');
      assert.match(diff.badge, /相对基准/);
    }
    assert.equal(
      panels.filter((panel) =>
        panel.webview.posted.some(
          (message) => message.type === 'nativeDiff' && message.reveal === true,
        ),
      ).length,
      1,
      'exactly one compared version should reveal the first difference',
    );

    const scroll = {
      type: 'syncScroll',
      kind: 'word',
      top: 123,
      left: 0,
      ratioTop: 0.2,
      ratioLeft: 0,
    };
    panels[1].emit(scroll);
    await waitFor(
      () =>
        [panels[0], panels[2], panels[3]].every((panel) =>
          panel.webview.posted.some(
            (message) => message.type === 'syncScroll' && message.top === 123,
          ),
        ),
      'multi-version scroll relay',
    );
    assert.equal(
      panels[1].webview.posted.some((message) => message.type === 'syncScroll'),
      false,
    );
  } finally {
    for (const panel of panels) {
      panel.dispose();
    }
    group.activeTab = previousTab;
  }

  // Selecting fewer than two versions is rejected.
  quickPickQueue.push((items) =>
    items.filter((item) => item.version?.kind === 'working'),
  );
  executedCommands.length = 0;
  warnings.length = 0;
  await command(Uri.file(path.join(repo, 'demo.docx')));
  assert.equal(executedCommands.filter((args) => args[0] === 'vscode.openWith').length, 0);
  assert.ok(warnings.some((message) => /至少选择两个版本/.test(message)));

  // Right-click context menus can supply a tab context object or Source
  // Control resource-state objects instead of a bare URI.
  const demoUri = Uri.file(path.join(repo, 'demo.docx'));
  quickPickQueue.push(
    () => undefined,
    () => undefined,
    () => undefined,
  );
  quickPickCalls.length = 0;
  executedCommands.length = 0;
  await command(demoUri, { groupId: 'group-1', editorIndex: 0 });
  await command([{ resourceUri: demoUri }]);
  await command({ resourceUri: demoUri });
  assert.equal(quickPickCalls.length, 3);
  for (const call of quickPickCalls) {
    assert.match(call.options.title, /demo\.docx/);
  }
  assert.equal(executedCommands.filter((args) => args[0] === 'vscode.openWith').length, 0);

  // A modified working tree should make the local file the default again.
  fs.copyFileSync(sample('demo.docx'), path.join(repo, 'demo.docx'));
  quickPickQueue.push(() => undefined);
  quickPickCalls.length = 0;
  await command(demoUri);
  assert.equal(quickPickCalls.length, 1);
  const dirtyVersionItems = quickPickCalls[0].items.filter((item) => item.version);
  assert.deepEqual(
    dirtyVersionItems
      .filter((item) => item.picked)
      .map((item) => item.version.kind),
    ['working', 'commit'],
    'a dirty working tree should be compared with the latest commit by default',
  );

  console.log(
    '✓ Multi-version picker, defaults, layout URIs, base highlighting and scroll sync',
  );
}

async function testEncryptedMultiVersion() {
  const repo = path.join(tempDir, 'git-encrypted-versions');
  fs.rmSync(repo, { recursive: true, force: true });
  fs.mkdirSync(repo, { recursive: true });
  fs.copyFileSync(
    path.join(__dirname, 'fixtures', 'demo-encrypted.xlsx'),
    path.join(repo, 'secure.xlsx'),
  );
  runGit(repo, ['init', '-q']);
  runGit(repo, ['config', 'user.name', 'Office Viewer Tests']);
  runGit(repo, ['config', 'user.email', 'office-viewer-tests@example.com']);
  runGit(repo, ['add', '.']);
  runGit(repo, ['commit', '-q', '-m', 'encrypted version 1']);
  fs.copyFileSync(
    path.join(__dirname, 'fixtures', 'demo-encrypted-v2.xlsx'),
    path.join(repo, 'secure.xlsx'),
  );
  runGit(repo, ['add', '.']);
  runGit(repo, ['commit', '-q', '-m', 'encrypted version 2']);

  const command = registeredCommands.get('officeViewer.compareVersions');
  assert.ok(command, 'multi-version command should be registered');
  quickPickQueue.length = 0;
  quickPickQueue.push((items) => items.filter((item) => item.version));
  executedCommands.length = 0;
  inputBoxQueue.length = 0;
  inputBoxCalls.length = 0;
  warnings.length = 0;
  errors.length = 0;

  let releasePassword;
  const passwordEntered = new Promise((resolve) => {
    releasePassword = resolve;
  });
  inputBoxQueue.push(() => passwordEntered);

  await command(Uri.file(path.join(repo, 'secure.xlsx')));
  const openCalls = executedCommands.filter((args) => args[0] === 'vscode.openWith');
  assert.equal(openCalls.length, 4, 'four encrypted versions should open');
  const versionUris = openCalls.map((args) => args[1]);
  for (const uri of versionUris) {
    assert.equal(uri.scheme, 'office-viewer-version');
  }

  const provider = customEditorRegistrations[0].provider;
  const group = tabGroupsHarness.group;
  const previousTab = group.activeTab;
  group.activeTab = {
    label: '',
    input: undefined,
    isPreview: false,
    isActive: true,
    group,
  };
  const panels = versionUris.map((uri) => {
    const document = provider.openCustomDocument(uri);
    const panel = createPanel();
    provider.resolveCustomEditor(document, panel, {
      isCancellationRequested: false,
      onCancellationRequested() {
        return { dispose() {} };
      },
    });
    return panel;
  });
  try {
    for (const panel of panels) {
      panel.emit({ type: 'ready' });
    }
    await waitFor(
      () =>
        panels.every((panel) =>
          panel.webview.posted.some((message) => message.type === 'meta'),
        ),
      'metadata for encrypted versions',
    );
    await waitFor(() => inputBoxCalls.length >= 1, 'shared password prompt');
    await sleep(300);
    assert.equal(
      inputBoxCalls.length,
      1,
      'all encrypted versions in one set should share a single prompt',
    );
    assert.equal(inputBoxCalls[0].options.password, true);
    assert.match(inputBoxCalls[0].options.prompt, /secure\.xlsx/);
    assert.doesNotMatch(inputBoxCalls[0].options.prompt, /\([0-9a-f]{7,}\)/);

    releasePassword('office-demo');
    await waitFor(
      () =>
        panels.every((panel) =>
          panel.webview.posted.some((message) => message.type === 'workbook'),
        ),
      'all encrypted versions decrypted',
      30000,
    );
    assert.equal(inputBoxCalls.length, 1, 'password should not be asked again');
    for (const panel of panels) {
      const workbook = panel.webview.posted.find((message) => message.type === 'workbook');
      assert.ok(workbook, 'each version should load after the shared password');
      assert.ok(workbook.sheets.length > 0);
    }
    await waitFor(
      () =>
        panels
          .slice(1)
          .every((panel) => panel.webview.posted.some((message) => message.type === 'nativeDiff')),
      'decrypted version differences',
      30000,
    );
    for (const panel of panels.slice(1)) {
      const diff = panel.webview.posted.find((message) => message.type === 'nativeDiff');
      assert.equal(diff.kind, 'excel');
      assert.ok(diff.total > 0);
      assert.match(diff.badge, /相对基准/);
    }
    assert.equal(
      panels.filter((panel) =>
        panel.webview.posted.some(
          (message) => message.type === 'nativeDiff' && message.reveal === true,
        ),
      ).length,
      1,
      'one encrypted compared version should reveal the first difference',
    );
    assert.equal(
      panels[0].webview.posted.some((message) => message.type === 'nativeDiff'),
      false,
      'the base encrypted version should remain unmarked',
    );
  } finally {
    for (const panel of panels) {
      panel.dispose();
    }
    group.activeTab = previousTab;
  }

  console.log('✓ Encrypted multi-version comparison shares one password prompt and differences');
}

async function testErrors() {
  // Unreadable file.
  const missingUri = Uri.file(path.join(tempDir, 'does-not-exist.docx'));
  const missing = await openSession(missingUri);
  missing.panel.emit({ type: 'ready' });
  await waitFor(() => missing.panel.webview.posted.length >= 2, 'missing file error');
  assert.deepEqual(typesOf(missing.panel.webview.posted.slice(0, 2)), ['meta', 'error']);
  assert.match(missing.panel.webview.posted[1].message, /无法读取此文件/);
  assert.ok(missing.panel.webview.posted[1].detail);
  missing.panel.dispose();

  // Empty file.
  const emptyDocx = path.join(tempDir, 'empty.docx');
  fs.writeFileSync(emptyDocx, Buffer.alloc(0));
  const empty = await openSession(Uri.file(emptyDocx));
  empty.panel.emit({ type: 'ready' });
  await waitFor(() => empty.panel.webview.posted.length >= 2, 'empty file error');
  assert.equal(empty.panel.webview.posted[1].type, 'error');
  assert.match(empty.panel.webview.posted[1].message, /文件内容为空/);
  empty.panel.dispose();

  // Malformed .docx.
  const badDocx = path.join(tempDir, 'broken.docx');
  fs.writeFileSync(badDocx, 'this is not a zip file');
  const broken = await openSession(Uri.file(badDocx));
  broken.panel.emit({ type: 'ready' });
  await waitFor(() => broken.panel.webview.posted.length >= 2, 'broken docx error');
  assert.equal(broken.panel.webview.posted[1].type, 'error');
  assert.match(broken.panel.webview.posted[1].message, /无法解析此 Word 文档/);
  broken.panel.dispose();

  // Unsupported extension when opening a document directly.
  assert.throws(
    () => customEditorRegistrations[0].provider.openCustomDocument(Uri.file(Uri.file(path.join(tempDir, 'x.txt')).fsPath)),
    /Unsupported office file/,
  );
  assert.ok(outputLines.some((line) => line.includes('Failed to read')));
  console.log('✓ Error handling');
}

async function main() {
  await testActivation();
  await testPreviewTheme();
  await testCommands();
  await testDocx();
  await testLegacyDoc();
  await testExcel();
  await testEncrypted();
  await testGitDiff();
  await testNativeCustomDiff();
  await testMultiVersionCompare();
  await testEncryptedMultiVersion();
  await testErrors();
  fs.rmSync(tempDir, { recursive: true, force: true });
  console.log('All extension host checks passed.');
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
