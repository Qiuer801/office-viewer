/*
 * Browser-level checks for the webview UI.
 *
 * The real bundled webview (dist/webview.js + dist/webview.css) runs inside a
 * local harness page that emulates the VS Code webview messaging API. Host
 * payloads are produced by the real parsers so that the checks cover the same
 * data shapes the extension sends.
 */
const assert = require('node:assert/strict');
const fs = require('node:fs');
const http = require('node:http');
const path = require('node:path');
const { chromium } = require('playwright-core');
const data = require('./.generated/ui-data.cjs');

const root = path.resolve(__dirname, '..');
const sample = (name) => path.join(root, 'sample', name);
const fixture = (name) => path.join(root, 'test', 'fixtures', name);
const screenshotDir = path.join(__dirname, 'screenshots');
fs.mkdirSync(screenshotDir, { recursive: true });

const EDGE =
  process.env.UI_TEST_BROWSER ||
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';

const HARNESS_CSS = `
  body.vscode-dark {
    --vscode-editorGroupHeader-tabsBackground: #252526;
    --vscode-editorGroup-border: #3c3c3c;
    --vscode-editor-background: #1e1e1e;
    --vscode-editor-foreground: #d4d4d4;
    --vscode-descriptionForeground: #9d9d9d;
    --vscode-focusBorder: #007fd4;
    --vscode-toolbar-hoverBackground: rgba(90, 93, 94, 0.31);
    --vscode-button-secondaryBackground: #3a3d41;
    --vscode-button-secondaryForeground: #cccccc;
    --vscode-button-hoverBackground: #1177bb;
    --vscode-button-background: #0e639c;
    --vscode-button-foreground: #ffffff;
    --vscode-inputValidation-warningBackground: #352a05;
    --vscode-inputValidation-warningForeground: #f0d58c;
    --vscode-inputValidation-warningBorder: rgba(204, 167, 0, 0.4);
    --vscode-editorWidget-border: #454545;
    --vscode-editorWidget-background: #252526;
    --vscode-textCodeBlock-background: rgba(128, 128, 128, 0.15);
    --vscode-errorForeground: #f14c4c;
    --vscode-list-hoverBackground: #2a2d2e;
    --vscode-sideBar-background: #252526;
    --vscode-sideBar-foreground: #cccccc;
    --vscode-font-family: 'Segoe UI', system-ui, sans-serif;
    --vscode-font-size: 13px;
    --vscode-editor-font-family: Consolas, monospace;
  }

  body.vscode-light {
    --vscode-editorGroupHeader-tabsBackground: #f3f3f3;
    --vscode-editorGroup-border: #d9d9d9;
    --vscode-editor-background: #ffffff;
    --vscode-editor-foreground: #333333;
    --vscode-descriptionForeground: #717171;
    --vscode-focusBorder: #0090f1;
    --vscode-toolbar-hoverBackground: rgba(184, 184, 184, 0.31);
    --vscode-button-secondaryBackground: #e5e5e5;
    --vscode-button-secondaryForeground: #333333;
    --vscode-button-hoverBackground: #006bb3;
    --vscode-button-background: #007acc;
    --vscode-button-foreground: #ffffff;
    --vscode-inputValidation-warningBackground: #fff8e1;
    --vscode-inputValidation-warningForeground: #6b4f00;
    --vscode-inputValidation-warningBorder: #e5c76b;
    --vscode-editorWidget-border: #d4d4d4;
    --vscode-editorWidget-background: #f3f3f3;
    --vscode-textCodeBlock-background: #f3f3f3;
    --vscode-errorForeground: #e51400;
    --vscode-list-hoverBackground: #e8e8e8;
    --vscode-sideBar-background: #f3f3f3;
    --vscode-sideBar-foreground: #333333;
    --vscode-font-family: 'Segoe UI', system-ui, sans-serif;
    --vscode-font-size: 13px;
    --vscode-editor-font-family: Consolas, monospace;
  }
`;

const HARNESS_HTML = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; font-src 'self' data:; script-src 'nonce-office-harness-nonce';">
  <title>Office Viewer webview harness</title>
  <style>${HARNESS_CSS}</style>
  <link rel="stylesheet" href="/webview.css">
</head>
<body class="vscode-dark">
  <div id="app"><div class="boot-screen"><span class="spinner"></span></div></div>
  <script nonce="office-harness-nonce">
    window.acquireVsCodeApi = function () {
      return {
        postMessage: function (message) {
          if (window.hostHandle) { window.hostHandle(message); }
        },
        getState: function () { return undefined; },
        setState: function () {}
      };
    };
  </script>
  <script nonce="office-harness-nonce" src="/webview.js"></script>
</body>
</html>`;

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function makeInfo(fileName, format, kind, filePath, locale = 'zh', overrides = {}) {
  return {
    fileName,
    format,
    kind,
    size: fs.statSync(filePath).size,
    locale,
    labels: data.getLabels(locale),
    canOpenWithDefault: true,
    ...overrides,
  };
}

function wordHostFactory(fileName, filePath, format, locale = 'zh', customHtml, infoOverrides) {
  const info = makeInfo(fileName, format, 'word', filePath, locale, infoOverrides);
  return (post) => {
    const events = { external: [], defaultOpens: 0, copies: [] };
    return {
      events,
      async handle(message) {
        switch (message.type) {
          case 'ready':
          case 'reload': {
            await post({ type: 'meta', info });
            if (typeof customHtml === 'string') {
              await post({ type: 'word', html: customHtml, notices: [] });
            } else if (format === 'doc') {
              const parsed = await data.loadLegacyDoc(filePath);
              await post({ type: 'word', html: parsed.html, notices: parsed.notices });
            } else {
              const parsed = await data.loadDocx(filePath);
              await post({ type: 'word', html: parsed.html, notices: parsed.notices });
            }
            break;
          }
          case 'openExternal':
            events.external.push(message.url);
            break;
          case 'openWithDefault':
            events.defaultOpens += 1;
            break;
          case 'copyText':
            events.copies.push(message.text);
            break;
          default:
            break;
        }
      },
    };
  };
}

function excelHostFactory(filePath, locale = 'zh', infoOverrides) {
  const workbook = data.openExcel(filePath, locale);
  const extension = path.extname(filePath).slice(1);
  const info = makeInfo(
    path.basename(filePath),
    extension,
    'excel',
    filePath,
    locale,
    infoOverrides,
  );
  return (post) => {
    const events = { external: [], defaultOpens: 0, copies: [] };
    return {
      events,
      async handle(message) {
        switch (message.type) {
          case 'ready':
          case 'reload':
            await post({ type: 'meta', info });
            await post({ type: 'workbook', sheets: workbook.sheets, notices: [] });
            break;
          case 'getSheet': {
            try {
              const sheet = workbook.getSheetData(message.index);
              await post({ type: 'sheet', index: message.index, data: sheet });
            } catch (error) {
              const messageText =
                error instanceof data.SheetTooLargeError
                  ? workbook.formatTooLargeMessage(error)
                  : error instanceof Error
                    ? error.message
                    : String(error);
              await post({ type: 'sheetError', index: message.index, message: messageText });
            }
            break;
          }
          case 'openExternal':
            events.external.push(message.url);
            break;
          case 'openWithDefault':
            events.defaultOpens += 1;
            break;
          case 'copyText':
            events.copies.push(message.text);
            break;
          default:
            break;
        }
      },
    };
  };
}

async function main() {
  const server = http.createServer((request, response) => {
    const url = new URL(request.url, 'http://127.0.0.1');
    if (url.pathname === '/favicon.ico') {
      response.writeHead(204);
      response.end();
      return;
    }
    let body;
    let type;
    if (url.pathname === '/' || url.pathname === '/index.html') {
      body = HARNESS_HTML;
      type = 'text/html; charset=utf-8';
    } else if (url.pathname === '/webview.js') {
      body = fs.readFileSync(path.join(root, 'dist', 'webview.js'));
      type = 'text/javascript; charset=utf-8';
    } else if (url.pathname === '/webview.css') {
      body = fs.readFileSync(path.join(root, 'dist', 'webview.css'));
      type = 'text/css; charset=utf-8';
    } else {
      response.writeHead(404);
      response.end('not found');
      return;
    }
    response.writeHead(200, { 'Content-Type': type, 'Cache-Control': 'no-store' });
    response.end(body);
  });

  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const origin = `http://127.0.0.1:${server.address().port}`;
  console.log(`harness at ${origin}`);

  const browser = await chromium.launch({
    executablePath: EDGE,
    headless: true,
    args: ['--disable-gpu', '--no-first-run', '--no-default-browser-check'],
  });

  const context = await browser.newContext({
    viewport: { width: 1280, height: 900 },
    deviceScaleFactor: 1,
  });
  try {
    await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin });
  } catch {
    // Clipboard permissions are optional; copy falls back to the host channel.
  }

  async function openPage(factory) {
    const page = await context.newPage();
    page.setDefaultTimeout(20000);
    let handler;
    const logs = { messages: [], console: [], pageErrors: [] };
    const post = (message) => page.evaluate((payload) => window.postMessage(payload, '*'), message);
    handler = factory(post);
    await page.exposeFunction('hostHandle', async (message) => {
      logs.messages.push(message);
      try {
        await handler.handle(message);
      } catch (error) {
        console.error('HOST HANDLER ERROR', error);
      }
    });
    page.on('console', (message) => {
      if (message.type() === 'error') {
        logs.console.push(message.text());
      }
    });
    page.on('pageerror', (error) => logs.pageErrors.push(String(error)));
    await page.goto(origin, { waitUntil: 'load' });
    return { page, handler, logs };
  }

  function assertClean(name, logs) {
    assert.deepEqual(logs.pageErrors, [], `${name}: page errors`);
    assert.deepEqual(logs.console, [], `${name}: console errors`);
  }

  async function setTheme(page, theme) {
    await page.evaluate((value) => {
      document.body.className = value;
    }, theme);
    await page.evaluate((payload) => {
      window.postMessage(payload, '*');
    }, { type: 'theme', theme: theme === 'vscode-light' ? 'light' : 'dark' });
    await sleep(120);
  }

  async function sendToWebview(page, message) {
    await page.evaluate((payload) => window.postMessage(payload, '*'), message);
    await sleep(100);
  }

  // -------------------------------------------------------------- Word
  async function testWord() {
    const { page, handler, logs } = await openPage(
      wordHostFactory('demo.docx', sample('demo.docx'), 'docx'),
    );
    await page.waitForSelector('.docx-content h1');
    await page.waitForFunction(() => {
      const images = Array.from(document.querySelectorAll('.docx-content img'));
      return images.length > 0 && images.every((image) => image.complete && image.naturalWidth > 0);
    });

    const initial = await page.evaluate(() => ({
      headings: document.querySelectorAll('.docx-content h1, .docx-content h2, .docx-content h3').length,
      images: document.querySelectorAll('.docx-content img').length,
      tables: document.querySelectorAll('.docx-content table').length,
      tableRows: document.querySelectorAll('.docx-content table tr').length,
      outlineVisible: !document.getElementById('outlineBtn').hidden,
      zoom: document.getElementById('zoomLabel').textContent,
      pageWidth: document.getElementById('docxPaper').getBoundingClientRect().width,
      viewportWidth: document.getElementById('docxScroll').clientWidth,
    }));
    assert.ok(initial.headings >= 5, 'expected headings');
    assert.equal(initial.images, 1);
    assert.equal(initial.tables, 1);
    assert.ok(initial.tableRows >= 4);
    assert.equal(initial.outlineVisible, true);
    assert.ok(initial.pageWidth <= initial.viewportWidth + 1, 'paper should fit the viewport');
    assert.match(await page.locator('.docx-content').textContent(), /Office Viewer 示例文档/);
    assert.equal(await page.locator('.docx-content th').first().textContent(), '模块');
    assert.equal(await page.locator('#versionBadge').isHidden(), true);
    await page.screenshot({ path: path.join(screenshotDir, 'word-dark.png') });
    console.log(`✓ Word document rendered (${initial.zoom})`);

    // Outline drawer navigation.
    await page.click('#outlineBtn');
    await page.waitForSelector('#outlineDrawer:not([hidden])');
    const outlineCount = await page.locator('.outline-item').count();
    assert.ok(outlineCount >= 5);
    await page.locator('.outline-item').nth(3).click();
    await page.waitForSelector('#outlineDrawer', { state: 'hidden' });

    // Zoom controls and fit-width.
    const zoomBefore = await page.textContent('#zoomLabel');
    await page.click('#zoomInBtn');
    const zoomAfter = await page.textContent('#zoomLabel');
    assert.notEqual(zoomBefore, zoomAfter);
    await page.click('#fitBtn');
    await page.waitForFunction(() => !document.getElementById('outlineDrawer') || true);
    const fitWidth = await page.evaluate(() => document.getElementById('docxPaper').getBoundingClientRect().width);
    assert.ok(fitWidth <= initial.viewportWidth);

    // External links and the open-with-default action post the right messages.
    await page.locator('.docx-content a').first().click();
    await sleep(80);
    assert.deepEqual(handler.events.external, ['https://example.com/office-viewer']);
    await page.click('#openDefaultBtn');
    await sleep(50);
    assert.equal(handler.events.defaultOpens, 1);

    // Reload replaces the content with a fresh payload.
    const reloadBefore = logs.messages.filter((message) => message.type === 'ready').length;
    await page.click('#reloadBtn');
    await page.waitForSelector('.docx-content h1');
    await sleep(200);
    const reloadAfter = logs.messages.filter((message) => message.type === 'ready').length;
    assert.equal(reloadBefore, reloadAfter);
    assert.ok(logs.messages.some((message) => message.type === 'reload'));

    await setTheme(page, 'vscode-light');
    const lightToolbar = await page.evaluate(
      () => getComputedStyle(document.querySelector('.toolbar')).backgroundColor,
    );
    assert.equal(lightToolbar, 'rgb(243, 243, 243)');
    await page.screenshot({ path: path.join(screenshotDir, 'word-light.png') });
    await setTheme(page, 'vscode-dark');

    // Narrow split-editor layout: actions must stay inside the toolbar.
    await page.setViewportSize({ width: 640, height: 800 });
    await sleep(200);
    const narrow = await page.evaluate(() => {
      const toolbar = document.querySelector('.toolbar');
      const rect = toolbar.getBoundingClientRect();
      const buttons = Array.from(toolbar.querySelectorAll('button')).filter(
        (button) => getComputedStyle(button).display !== 'none',
      );
      const right = Math.max(...buttons.map((button) => button.getBoundingClientRect().right));
      return { right, toolbarRight: rect.right, scrollWidth: toolbar.scrollWidth, clientWidth: toolbar.clientWidth };
    });
    assert.ok(narrow.right <= narrow.toolbarRight + 1, `toolbar overflow at 640px: ${JSON.stringify(narrow)}`);
    assert.ok(narrow.scrollWidth <= narrow.clientWidth + 1, 'toolbar should not scroll horizontally');
    await page.screenshot({ path: path.join(screenshotDir, 'word-narrow.png') });
    await page.setViewportSize({ width: 1280, height: 900 });

    assertClean('word', logs);
    await page.close();
    console.log('✓ Word interactions');
  }

  async function testLegacyDoc() {
    const { page, logs } = await openPage(
      wordHostFactory('legacy-sample.doc', path.join(__dirname, 'fixtures', 'legacy-sample.doc'), 'doc'),
    );
    await page.waitForSelector('.docx-content p');
    const text = await page.locator('.docx-content').textContent();
    assert.match(text, /Hello World/);
    assert.equal(await page.isVisible('#noticeBar'), true);
    assert.match(await page.locator('#noticeBar').textContent(), /旧版 \.doc/);
    assert.equal(await page.isVisible('#outlineBtn'), false);
    await page.screenshot({ path: path.join(screenshotDir, 'word-legacy.png') });
    assertClean('legacy-doc', logs);
    await page.close();
    console.log('✓ Legacy .doc fallback');
  }

  async function testWordSanitization() {
    const hostileHtml = [
      '<script>window.__pwned = true</script>',
      '<p onclick="window.__clicked = true">Safe paragraph</p>',
      '<img src="data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==" onerror="window.__imgError = true" alt="bad">',
      '<a href="javascript:window.__link=1">Bad link</a>',
      '<iframe src="https://example.com"></iframe>',
      '<p style="position:fixed;inset:0">Styled paragraph</p>',
    ].join('');
    const { page, logs } = await openPage(
      wordHostFactory('hostile.docx', sample('demo.docx'), 'docx', 'zh', hostileHtml),
    );
    await page.waitForSelector('.docx-content p');
    await page.locator('.docx-content p').first().click();
    await sleep(150);
    const state = await page.evaluate(() => ({
      pwned: window.__pwned,
      clicked: window.__clicked,
      imgError: window.__imgError,
      link: window.__link,
      script: document.querySelectorAll('.docx-content script').length,
      iframe: document.querySelectorAll('.docx-content iframe').length,
      style: document.querySelectorAll('.docx-content [style]').length,
      jsHref: document.querySelectorAll('.docx-content a[href^="javascript:"]').length,
      text: document.querySelector('.docx-content').textContent,
    }));
    assert.equal(state.pwned, undefined);
    assert.equal(state.clicked, undefined);
    assert.equal(state.imgError, undefined);
    assert.equal(state.link, undefined);
    assert.equal(state.script, 0);
    assert.equal(state.iframe, 0);
    assert.equal(state.style, 0);
    assert.equal(state.jsHref, 0);
    assert.match(state.text, /Safe paragraph/);
    assertClean('word-sanitize', logs);
    await page.close();
    console.log('✓ Word HTML sanitization');
  }

  async function testWordDiffHighlight() {
    const diff = await data.nativeDiff(
      sample('demo.docx'),
      sample('demo-v2.docx'),
      'docx',
    );

    let opened = await openPage(
      wordHostFactory('demo-v2.docx', sample('demo-v2.docx'), 'docx'),
    );
    await opened.page.waitForSelector('.docx-content h1');
    await sendToWebview(opened.page, diff.modified);
    await opened.page.waitForSelector('.docx-content .diff-added');
    const modified = await opened.page.evaluate(() => ({
      changed: document.querySelectorAll('.docx-content .diff-changed').length,
      added: document.querySelectorAll('.docx-content .diff-added').length,
      removed: document.querySelectorAll('.docx-content .diff-removed').length,
      badgeHidden: document.getElementById('diffBadge').hidden,
      badge: document.getElementById('diffBadge').textContent,
      titleChanged: Array.from(document.querySelectorAll('.docx-content > h1')).some((h1) =>
        h1.classList.contains('diff-changed'),
      ),
    }));
    assert.equal(modified.changed, 1);
    assert.equal(modified.added, 1);
    assert.equal(modified.removed, 0);
    assert.equal(modified.titleChanged, true);
    assert.equal(modified.badgeHidden, false);
    assert.match(modified.badge, /修改后 · 差异 2 处/);
    await opened.page.screenshot({
      path: path.join(screenshotDir, 'word-diff-modified.png'),
    });
    assertClean('word-diff-modified', opened.logs);
    await opened.page.close();

    opened = await openPage(wordHostFactory('demo.docx', sample('demo.docx'), 'docx'));
    await opened.page.waitForSelector('.docx-content h1');
    await sendToWebview(opened.page, diff.original);
    await opened.page.waitForSelector('.docx-content .diff-changed');
    const original = await opened.page.evaluate(() => ({
      changed: document.querySelectorAll('.docx-content .diff-changed').length,
      added: document.querySelectorAll('.docx-content .diff-added').length,
      removed: document.querySelectorAll('.docx-content .diff-removed').length,
      badge: document.getElementById('diffBadge').textContent,
    }));
    assert.equal(original.changed, 1);
    assert.equal(original.added, 0);
    assert.equal(original.removed, 0);
    assert.match(original.badge, /原始版本 · 差异 2 处/);
    assertClean('word-diff-original', opened.logs);
    await opened.page.close();
    console.log('✓ Word diff highlights');
  }

  async function testWordScrollSync() {
    const original = await openPage(
      wordHostFactory('demo.docx', sample('demo.docx'), 'docx'),
    );
    const modified = await openPage(
      wordHostFactory('demo-v2.docx', sample('demo-v2.docx'), 'docx'),
    );
    try {
      for (const opened of [original, modified]) {
        await opened.page.waitForSelector('.docx-content h1');
      }
      await sleep(350);
      await original.page.bringToFront();

      const metrics = await original.page.evaluate(() => {
        const scroll = document.getElementById('docxScroll');
        return { maxTop: scroll.scrollHeight - scroll.clientHeight };
      });
      assert.ok(metrics.maxTop > 300, 'word comparison should be scrollable');

      await original.page.evaluate(() => {
        const scroll = document.getElementById('docxScroll');
        scroll.scrollTop = (scroll.scrollHeight - scroll.clientHeight) * 0.45;
      });
      await sleep(200);
      const message = original.logs.messages
        .filter((entry) => entry.type === 'syncScroll')
        .at(-1);
      assert.ok(message, 'local scroll should emit syncScroll');
      assert.equal(message.kind, 'word');
      assert.ok(
        message.ratioTop > 0.4 && message.ratioTop < 0.5,
        `unexpected word scroll ratio ${message.ratioTop}`,
      );

      const receiverMessagesBefore = modified.logs.messages.filter(
        (entry) => entry.type === 'syncScroll',
      ).length;
      await modified.page.bringToFront();
      await sleep(80);
      await sendToWebview(modified.page, message);
      await sleep(250);
      const applied = await modified.page.evaluate(() => {
        const scroll = document.getElementById('docxScroll');
        const maxTop = scroll.scrollHeight - scroll.clientHeight;
        return { ratioTop: maxTop > 0 ? scroll.scrollTop / maxTop : 0 };
      });
      assert.ok(
        Math.abs(applied.ratioTop - message.ratioTop) < 0.01,
        `word scroll ratio was ${applied.ratioTop}, expected ${message.ratioTop}`,
      );
      assert.equal(
        modified.logs.messages.filter((entry) => entry.type === 'syncScroll').length,
        receiverMessagesBefore,
        'remote word scroll should not be echoed back',
      );
      assertClean('word-scroll-sync', original.logs);
      assertClean('word-scroll-sync', modified.logs);
    } finally {
      await original.page.close();
      await modified.page.close();
    }
    console.log('✓ Word scroll sync');
  }

  // -------------------------------------------------------------- Excel
  async function testExcel() {
    const { page, handler, logs } = await openPage(excelHostFactory(sample('demo.xlsx')));
    await page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    await page.waitForSelector('.sheet-tab');
    await page.waitForFunction(() => document.querySelectorAll('.sheet-tab').length === 3);

    const tabs = await page.locator('.sheet-tab').allTextContents();
    assert.deepEqual(tabs, ['销售概览', '函数示例', '空表']);
    assert.match(await page.locator('#sheetCountMeta').textContent(), /3 个工作表/);

    const titleCell = page.locator('td.cell[data-r="0"][data-c="0"]');
    await titleCell.waitFor();
    assert.equal(await page.locator('#versionBadge').isHidden(), true);
    assert.equal(await titleCell.getAttribute('colspan'), '7');
    assert.equal(await titleCell.textContent(), '2026 年第三季度销售概览');

    const initial = await page.evaluate(() => ({
      colHeads: document.querySelectorAll('#sheetHead .col-head').length,
      rowHeaders: document.querySelectorAll('#sheetBody .row-head').length,
      bodyRows: document.querySelectorAll('#sheetBody tr:not(.spacer-row)').length,
      toolbarRight: Math.max(
        ...Array.from(document.querySelectorAll('.toolbar button'))
          .filter((button) => getComputedStyle(button).display !== 'none')
          .map((button) => button.getBoundingClientRect().right),
      ),
    }));
    assert.equal(initial.colHeads, 7);
    assert.ok(initial.rowHeaders >= 10);
    assert.ok(initial.bodyRows < 60, 'rows should be virtualized');
    assert.ok(initial.toolbarRight <= 1280);

    // Select a formula cell and inspect the formula bar.
    const formulaCell = page.locator('td.cell[data-r="3"][data-c="4"]');
    await formulaCell.scrollIntoViewIfNeeded();
    await formulaCell.click();
    assert.equal(await page.textContent('#cellAddress'), 'E4');
    assert.equal(await page.textContent('#formulaText'), '=C4*D4');
    assert.equal(await page.locator('#copyBtn').isDisabled(), false);
    assert.equal(await page.locator('td.cell[data-r="3"][data-c="4"].selected').count(), 1);
    assert.equal(await page.locator('.col-head[data-c="4"].active').count(), 1);
    assert.equal(await page.locator('.row-head[data-r="3"].active').count(), 1);
    await page.screenshot({ path: path.join(screenshotDir, 'excel-dark.png') });
    console.log('✓ Excel workbook rendered');

    // Scroll to the merged totals row and confirm virtualization + merge spans.
    await page.evaluate(() => {
      document.getElementById('gridScroll').scrollTop = 28 * 21;
    });
    await page.waitForFunction(() => Boolean(document.querySelector('td.cell[data-r="20"][data-c="0"]')));
    const totalCell = page.locator('td.cell[data-r="20"][data-c="0"]');
    await totalCell.click();
    assert.equal(await totalCell.textContent(), '合计');
    assert.equal(await totalCell.getAttribute('colspan'), '2');
    assert.equal(await page.textContent('#cellAddress'), 'A21');
    assert.equal(await page.textContent('#formulaText'), '合计');
    const visibleCount = await page.locator('#sheetBody tr:not(.spacer-row)').count();
    assert.ok(visibleCount < 60);

    // Jump to the last row; check the rowh Height and the long-text tooltip.
    await page.evaluate(() => {
      const scroll = document.getElementById('gridScroll');
      scroll.scrollTop = scroll.scrollHeight;
    });
    await page.waitForSelector('td.cell[data-r="24"][data-c="0"]');
    const longCell = page.locator('td.cell[data-r="24"][data-c="0"]');
    assert.match(await longCell.textContent(), /^超长文本/);
    assert.ok((await longCell.getAttribute('title')).length > 30);
    assert.equal(await longCell.evaluate((element) => element.classList.contains('num')), false);

    // Switch sheets.
    await page.locator('.sheet-tab', { hasText: '函数示例' }).click();
    await page.waitForFunction(
      () => document.querySelector('td.cell[data-r="1"][data-c="0"]')?.textContent === '数字',
    );
    const mergeCell = page.locator('td.cell[data-r="7"][data-c="1"]');
    await mergeCell.scrollIntoViewIfNeeded();
    assert.equal(await mergeCell.getAttribute('rowspan'), '2');
    assert.equal(await mergeCell.getAttribute('colspan'), '2');
    assert.equal(await mergeCell.textContent(), '这个单元格跨越 B8:C9');
    const errorCell = page.locator('td.cell[data-r="4"][data-c="1"]');
    await errorCell.click();
    assert.equal(await page.textContent('#cellAddress'), 'B5');
    assert.equal(await page.textContent('#formulaText'), '#DIV/0!');

    const link = page.locator('td.cell[data-r="6"][data-c="1"] .cell-link');
    await link.scrollIntoViewIfNeeded();
    await link.click();
    await sleep(80);
    assert.deepEqual(handler.events.external, ['https://sheetjs.com/']);

    await page.locator('td.cell[data-r="5"][data-c="1"]').click();
    assert.equal(await page.textContent('#cellAddress'), 'B6');
    assert.equal(await page.textContent('#formulaText'), '=B2*2');

    // Copy the selected cell's value.
    await page.click('#copyBtn');
    await sleep(120);
    let clipboardText;
    try {
      clipboardText = await page.evaluate(() => navigator.clipboard.readText());
    } catch {
      clipboardText = undefined;
    }
    if (clipboardText !== '2,469.00') {
      assert.ok(handler.events.copies.includes('2,469.00') || clipboardText === '2,469.00');
    }
    assert.equal(await page.getAttribute('#copyBtn', 'title'), '已复制');
    await sleep(1600);
    assert.equal(await page.getAttribute('#copyBtn', 'title'), '复制单元格内容');

    // Empty sheet and back to the first sheet, which is served from cache.
    await page.locator('.sheet-tab', { hasText: '空表' }).click();
    await page.waitForFunction(
      () => document.getElementById('gridState')?.textContent?.includes('此工作表为空'),
    );
    assert.equal(await page.isVisible('#sheetTable'), false);

    await page.locator('.sheet-tab', { hasText: '销售概览' }).click();
    await page.waitForSelector('td.cell[data-r="0"][data-c="0"]');
    const cacheRequests = logs.messages.filter(
      (message) => message.type === 'getSheet' && message.index === 0,
    ).length;
    assert.equal(cacheRequests, 1, 'cached sheet should not be requested twice');
    assert.equal(await page.textContent('#cellAddress'), 'A21');
    assert.equal(await page.textContent('#formulaText'), '合计');

    await setTheme(page, 'vscode-light');
    const lightToolbar = await page.evaluate(
      () => getComputedStyle(document.querySelector('.toolbar')).backgroundColor,
    );
    assert.equal(lightToolbar, 'rgb(243, 243, 243)');
    await page.screenshot({ path: path.join(screenshotDir, 'excel-light.png') });
    await setTheme(page, 'vscode-dark');

    assertClean('excel', logs);
    await page.close();
    console.log('✓ Excel interactions');
  }

  async function testExcelDiffHighlight() {
    const diff = await data.nativeDiff(
      sample('demo.xlsx'),
      sample('demo-v2.xlsx'),
      'xlsx',
    );

    let opened = await openPage(excelHostFactory(sample('demo-v2.xlsx')));
    await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    await sendToWebview(opened.page, diff.modified);
    await opened.page.waitForSelector('td.cell.diff-changed');
    const top = await opened.page.evaluate(() => ({
      changedA1: document
        .querySelector('td.cell[data-r="0"][data-c="0"]')
        .classList.contains('diff-changed'),
      changedRowHead: document
        .querySelector('th.row-head[data-r="0"]')
        .classList.contains('diff-changed'),
      changedColHead: document
        .querySelector('th.col-head[data-c="0"]')
        .classList.contains('diff-changed'),
      diffTabs: Array.from(document.querySelectorAll('.sheet-tab.has-diff')).map(
        (tab) => tab.textContent,
      ),
      badge: document.getElementById('diffBadge').textContent,
    }));
    assert.equal(top.changedA1, true);
    assert.equal(top.changedRowHead, true);
    assert.equal(top.changedColHead, true);
    assert.deepEqual(top.diffTabs, ['销售概览']);
    assert.match(top.badge, /修改后 · 差异 2 处/);
    await opened.page.evaluate(() => {
      const scroll = document.getElementById('gridScroll');
      scroll.scrollTop = scroll.scrollHeight;
    });
    await opened.page.waitForSelector('td.cell[data-r="25"][data-c="0"]');
    assert.equal(
      await opened.page.locator('td.cell[data-r="25"][data-c="0"]').evaluate(
        (cell) => cell.classList.contains('diff-added'),
      ),
      true,
    );
    assert.equal(
      await opened.page.locator('th.row-head[data-r="25"]').evaluate(
        (cell) => cell.classList.contains('diff-added'),
      ),
      true,
    );
    assert.equal(
      await opened.page.locator('th.col-head[data-c="0"]').evaluate(
        (cell) => cell.classList.contains('diff-changed'),
      ),
      true,
      'a column containing both changed and added cells should be marked as changed',
    );
    await opened.page.evaluate(() => {
      document.getElementById('gridScroll').scrollTop = 0;
    });
    await opened.page.screenshot({
      path: path.join(screenshotDir, 'excel-diff-modified.png'),
    });
    assertClean('excel-diff-modified', opened.logs);
    await opened.page.close();

    opened = await openPage(excelHostFactory(sample('demo.xlsx')));
    await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    await sendToWebview(opened.page, diff.original);
    await opened.page.waitForSelector('td.cell.diff-changed');
    const original = await opened.page.evaluate(() => ({
      addedCells: document.querySelectorAll('td.cell.diff-added').length,
      changedCells: document.querySelectorAll('td.cell.diff-changed').length,
      changedRowHead: document
        .querySelector('th.row-head[data-r="0"]')
        .classList.contains('diff-changed'),
      changedColHead: document
        .querySelector('th.col-head[data-c="0"]')
        .classList.contains('diff-changed'),
      badge: document.getElementById('diffBadge').textContent,
    }));
    assert.equal(original.addedCells, 0);
    assert.equal(original.changedCells, 1);
    assert.equal(original.changedRowHead, true);
    assert.equal(original.changedColHead, true);
    assert.match(original.badge, /原始版本 · 差异 2 处/);
    assertClean('excel-diff-original', opened.logs);
    await opened.page.close();
    console.log('✓ Excel diff highlights');
  }

  async function testFormattingDiff() {
    const wordDiff = await data.nativeDiff(
      fixture('word-style-base.docx'),
      fixture('word-style-changed.docx'),
      'docx',
    );
    let opened = await openPage(
      wordHostFactory(
        'word-style-changed.docx',
        fixture('word-style-changed.docx'),
        'docx',
      ),
    );
    await opened.page.waitForSelector('.docx-content p');
    await sendToWebview(opened.page, wordDiff.modified);
    await opened.page.waitForSelector('.docx-content .diff-changed');
    const word = await opened.page.evaluate(() => ({
      changed: document.querySelectorAll('.docx-content .diff-changed').length,
      added: document.querySelectorAll('.docx-content .diff-added').length,
      removed: document.querySelectorAll('.docx-content .diff-removed').length,
      plain: document
        .querySelector('.docx-content > p')
        ?.classList.contains('diff-changed'),
      badge: document.getElementById('diffBadge').textContent,
    }));
    assert.equal(word.changed, 12);
    assert.equal(word.added, 0);
    assert.equal(word.removed, 0);
    assert.equal(word.plain, false);
    assert.match(word.badge, /修改后 · 差异 12 处/);
    await opened.page.screenshot({
      path: path.join(screenshotDir, 'word-format-diff.png'),
    });
    assertClean('word-format-diff', opened.logs);
    await opened.page.close();

    const excelDiff = await data.nativeDiff(
      fixture('excel-style-base.xlsx'),
      fixture('excel-style-changed.xlsx'),
      'xlsx',
    );
    opened = await openPage(excelHostFactory(fixture('excel-style-changed.xlsx')));
    await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    await sendToWebview(opened.page, excelDiff.modified);
    await opened.page.waitForSelector('td.cell.diff-changed');
    const excel = await opened.page.evaluate(() => ({
      changedCells: document.querySelectorAll('td.cell.diff-changed').length,
      blankStyledCell: document
        .querySelector('td.cell[data-r="1"][data-c="2"]')
        ?.classList.contains('diff-changed'),
      changedRow: document
        .querySelector('th.row-head[data-r="1"]')
        ?.classList.contains('diff-changed'),
      changedColumn: document
        .querySelector('th.col-head[data-c="2"]')
        ?.classList.contains('diff-changed'),
      diffTabs: Array.from(document.querySelectorAll('.sheet-tab.has-diff')).map(
        (tab) => tab.textContent,
      ),
      badge: document.getElementById('diffBadge').textContent,
    }));
    assert.equal(excel.changedCells, 9);
    assert.equal(excel.blankStyledCell, true);
    assert.equal(excel.changedRow, true);
    assert.equal(excel.changedColumn, true);
    assert.deepEqual(excel.diffTabs, ['样式对比']);
    assert.match(excel.badge, /修改后 · 差异 9 处/);
    await opened.page.screenshot({
      path: path.join(screenshotDir, 'excel-format-diff.png'),
    });
    assertClean('excel-format-diff', opened.logs);
    await opened.page.close();
    console.log('✓ Formatting-only diff highlights');
  }

  async function testExcelScrollSync() {
    const sender = await openPage(excelHostFactory(sample('tall.xlsx')));
    const receiver = await openPage(excelHostFactory(sample('tall.xlsx')));
    try {
      for (const opened of [sender, receiver]) {
        await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
      }
      await sleep(250);
      await sender.page.bringToFront();

      const metrics = await sender.page.evaluate(() => {
        const scroll = document.getElementById('gridScroll');
        return { maxTop: scroll.scrollHeight - scroll.clientHeight };
      });
      assert.ok(metrics.maxTop > 5000, 'tall sheet should be scrollable');

      await sender.page.evaluate(() => {
        document.getElementById('gridScroll').scrollTop = 5600;
      });
      await sleep(200);
      const message = sender.logs.messages
        .filter((entry) => entry.type === 'syncScroll')
        .at(-1);
      assert.ok(message, 'local grid scroll should emit syncScroll');
      assert.equal(message.kind, 'excel');
      assert.ok(message.sheetName, 'Excel scroll sync should include the sheet name');
      assert.ok(Math.abs(message.top - 5600) < 1);

      const receiverMessagesBefore = receiver.logs.messages.filter(
        (entry) => entry.type === 'syncScroll',
      ).length;
      await receiver.page.bringToFront();
      await sleep(80);
      await sendToWebview(receiver.page, message);
      await sleep(250);
      const receiverTop = await receiver.page.evaluate(
        () => document.getElementById('gridScroll').scrollTop,
      );
      assert.ok(
        Math.abs(receiverTop - message.top) < 1,
        `Excel scroll position was ${receiverTop}, expected ${message.top}`,
      );
      assert.equal(
        receiver.logs.messages.filter((entry) => entry.type === 'syncScroll').length,
        receiverMessagesBefore,
        'remote Excel scroll should not be echoed back',
      );

      // A pane zoomed to 120% should still align rows with a pane at 100%.
      await sender.page.bringToFront();
      await sender.page.click('#zoomInBtn');
      await sender.page.click('#zoomInBtn');
      await sleep(250);
      await sender.page.evaluate(() => {
        document.getElementById('gridScroll').scrollTop = 6000;
      });
      await sleep(250);
      const zoomMessage = sender.logs.messages
        .filter((entry) => entry.type === 'syncScroll')
        .at(-1);
      assert.ok(zoomMessage);
      assert.ok(Math.abs(zoomMessage.zoom - 1.2) < 0.001);
      await receiver.page.bringToFront();
      await sleep(80);
      await sendToWebview(receiver.page, zoomMessage);
      await sleep(250);
      const scaledReceiverTop = await receiver.page.evaluate(
        () => document.getElementById('gridScroll').scrollTop,
      );
      assert.ok(
        Math.abs(scaledReceiverTop - zoomMessage.top / zoomMessage.zoom) < 2,
        `zoomed Excel scroll position was ${scaledReceiverTop}, expected ${zoomMessage.top / zoomMessage.zoom}`,
      );

      await sender.page.bringToFront();
      await sleep(80);
      await sender.page.locator('.sheet-tab', { hasText: '偏移起点' }).click();
      await sender.page.waitForFunction(
        () => document.querySelector('.sheet-tab.active')?.textContent === '偏移起点',
      );
      await sleep(200);
      const sheetMessage = sender.logs.messages
        .filter((entry) => entry.type === 'syncSheet')
        .at(-1);
      assert.ok(sheetMessage, 'switching sheets should emit syncSheet');
      assert.equal(sheetMessage.kind, 'excel');
      assert.equal(sheetMessage.sheetName, '偏移起点');

      const receiverSheetMessagesBefore = receiver.logs.messages.filter(
        (entry) => entry.type === 'syncSheet',
      ).length;
      await receiver.page.bringToFront();
      await sleep(80);
      await sendToWebview(receiver.page, sheetMessage);
      await receiver.page.waitForFunction(
        () => document.querySelector('.sheet-tab.active')?.textContent === '偏移起点',
      );
      await sleep(200);
      assert.equal(
        receiver.logs.messages.filter((entry) => entry.type === 'syncSheet').length,
        receiverSheetMessagesBefore,
        'remote sheet switch should not be echoed back',
      );
      assertClean('excel-scroll-sync', sender.logs);
      assertClean('excel-scroll-sync', receiver.logs);
    } finally {
      await sender.page.close();
      await receiver.page.close();
    }
    console.log('✓ Excel scroll and sheet sync');
  }

  async function testVersionBadges() {
    let opened = await openPage(
      wordHostFactory('demo.docx', sample('demo.docx'), 'docx', 'zh', undefined, {
        versionLabel: '基准 · abc1234',
        versionDetail: '基准版本 · 2026-12-20 · 详细说明',
        versionAccent: '#2563eb',
      }),
    );
    await opened.page.waitForSelector('.docx-content h1');
    const before = await opened.page.evaluate(() => {
      const badge = document.getElementById('versionBadge');
      return {
        hidden: badge.hidden,
        text: badge.textContent,
        title: badge.title,
        background: getComputedStyle(badge).backgroundColor,
      };
    });
    assert.equal(before.hidden, false);
    assert.equal(before.text, '基准 · abc1234');
    assert.equal(before.title, '基准版本 · 2026-12-20 · 详细说明');
    assert.equal(before.background, 'rgb(37, 99, 235)');
    const wordDiff = await data.nativeDiff(
      sample('demo.docx'),
      sample('demo-v2.docx'),
      'docx',
    );
    await sendToWebview(opened.page, {
      ...wordDiff.original,
      badge: '相对基准 · 2 处差异',
    });
    await opened.page.waitForSelector('#diffBadge:not([hidden])');
    assert.equal(
      await opened.page.locator('#diffBadge').textContent(),
      '相对基准 · 2 处差异',
    );
    const wordAccent = await opened.page.evaluate(() => {
      const changed = document.querySelector('.docx-content .diff-changed');
      return {
        badge: getComputedStyle(document.getElementById('diffBadge')).backgroundColor,
        marker: changed ? getComputedStyle(changed).boxShadow : '',
      };
    });
    assert.equal(wordAccent.badge, 'rgb(37, 99, 235)');
    assert.match(wordAccent.marker, /rgb\(37, 99, 235\)/);
    await opened.page.screenshot({
      path: path.join(screenshotDir, 'word-version-accent.png'),
    });
    assertClean('word-version-badge', opened.logs);
    await opened.page.close();

    opened = await openPage(
      excelHostFactory(sample('demo-v2.xlsx'), 'zh', {
        versionLabel: 'b61b11c',
        versionDetail: '2026-12-23 · 测试用户 · version 2',
        versionAccent: '#be185d',
      }),
    );
    await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    const excelBefore = await opened.page.evaluate(() => {
      const badge = document.getElementById('versionBadge');
      return {
        hidden: badge.hidden,
        text: badge.textContent,
        title: badge.title,
        background: getComputedStyle(badge).backgroundColor,
      };
    });
    assert.equal(excelBefore.hidden, false);
    assert.equal(excelBefore.text, 'b61b11c');
    assert.equal(excelBefore.title, '2026-12-23 · 测试用户 · version 2');
    assert.equal(excelBefore.background, 'rgb(190, 24, 93)');
    const excelDiff = await data.nativeDiff(
      sample('demo.xlsx'),
      sample('demo-v2.xlsx'),
      'xlsx',
    );
    await sendToWebview(opened.page, {
      ...excelDiff.modified,
      badge: '相对基准 · 2 处差异',
    });
    await opened.page.waitForSelector('#diffBadge:not([hidden])');
    assert.equal(
      await opened.page.locator('#diffBadge').textContent(),
      '相对基准 · 2 处差异',
    );
    const excelAccent = await opened.page.evaluate(() => {
      const cell = document.querySelector('td.cell.diff-changed');
      const colHead = document.querySelector('th.col-head.diff-changed');
      const rowHead = document.querySelector('th.row-head.diff-changed');
      return {
        badge: getComputedStyle(document.getElementById('diffBadge')).backgroundColor,
        cell: cell ? getComputedStyle(cell).backgroundImage : '',
        colHead: colHead ? getComputedStyle(colHead).backgroundImage : '',
        rowHead: rowHead ? getComputedStyle(rowHead).backgroundImage : '',
      };
    });
    assert.equal(excelAccent.badge, 'rgb(190, 24, 93)');
    assert.match(excelAccent.cell, /rgb\(190, 24, 93\)/);
    assert.match(excelAccent.colHead, /rgb\(190, 24, 93\)/);
    assert.match(excelAccent.rowHead, /rgb\(190, 24, 93\)/);
    await opened.page.screenshot({
      path: path.join(screenshotDir, 'excel-version-accent.png'),
    });
    assertClean('excel-version-badge', opened.logs);
    await opened.page.close();
    console.log('✓ Version accents, badges and comparison labels');
  }

  async function testDiffReveal() {
    let opened = await openPage(excelHostFactory(sample('tall.xlsx')));
    await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    assert.equal(
      await opened.page.evaluate(() => document.getElementById('gridScroll').scrollTop),
      0,
    );
    await sendToWebview(opened.page, {
      type: 'nativeDiff',
      kind: 'excel',
      side: 'modified',
      total: 1,
      sheets: [
        {
          name: '长表',
          status: 'changed',
          cells: [{ r: 4000, c: 6, kind: 'changed' }],
        },
      ],
      badge: '相对基准 · 1 处差异',
      reveal: true,
    });
    await opened.page.waitForFunction(
      () => document.getElementById('gridScroll').scrollTop > 0,
    );
    await opened.page.waitForSelector('td.cell[data-r="4000"][data-c="6"]');
    const excelReveal = await opened.page.evaluate(() => {
      const scroll = document.getElementById('gridScroll');
      const cell = document.querySelector('td.cell[data-r="4000"][data-c="6"]');
      const viewport = scroll.getBoundingClientRect();
      const rect = cell.getBoundingClientRect();
      return {
        top: scroll.scrollTop,
        marked: cell.classList.contains('diff-changed'),
        visible:
          rect.left >= viewport.left &&
          rect.right <= viewport.right &&
          rect.top >= viewport.top &&
          rect.bottom <= viewport.bottom,
      };
    });
    assert.ok(excelReveal.top > 0);
    assert.equal(excelReveal.marked, true);
    assert.equal(excelReveal.visible, true);
    assertClean('excel-reveal', opened.logs);
    await opened.page.close();

    opened = await openPage(wordHostFactory('demo.docx', sample('demo.docx'), 'docx'));
    await opened.page.waitForSelector('.docx-content h1');
    await opened.page.waitForFunction(() => {
      const images = Array.from(document.querySelectorAll('.docx-content img'));
      return images.length > 0 && images.every((image) => image.complete && image.naturalWidth > 0);
    });
    const blockCount = await opened.page.evaluate(
      () => document.querySelectorAll('.docx-content > *').length,
    );
    assert.ok(blockCount > 2, 'demo document should have several blocks');
    await sendToWebview(opened.page, {
      type: 'nativeDiff',
      kind: 'word',
      side: 'modified',
      total: 1,
      blockParent: 'content',
      blockCount,
      changes: [{ index: blockCount - 1, kind: 'changed' }],
      badge: '相对基准 · 1 处差异',
      reveal: true,
    });
    await opened.page.waitForFunction(
      () => document.getElementById('docxScroll').scrollTop > 0,
    );
    const wordReveal = await opened.page.evaluate((lastIndex) => {
      const scroll = document.getElementById('docxScroll');
      const block = document.querySelectorAll('.docx-content > *')[lastIndex];
      const viewport = scroll.getBoundingClientRect();
      const rect = block.getBoundingClientRect();
      return {
        top: scroll.scrollTop,
        marked: block.classList.contains('diff-changed'),
        visible:
          rect.left >= viewport.left &&
          rect.right <= viewport.right &&
          rect.top >= viewport.top &&
          rect.bottom <= viewport.bottom,
      };
    }, blockCount - 1);
    assert.ok(wordReveal.top > 0);
    assert.equal(wordReveal.marked, true);
    assert.equal(wordReveal.visible, true);
    assertClean('word-reveal', opened.logs);
    await opened.page.close();
    console.log('✓ First differences revealed in Word and Excel');
  }

  async function testThemeAndZoom() {
    let opened = await openPage(excelHostFactory(sample('demo.xlsx')));
    await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    assert.equal(
      await opened.page.evaluate(() => document.body.dataset.previewTheme),
      'dark',
    );
    assert.equal(
      await opened.page.getAttribute('#themeBtn', 'title'),
      '切换到白色主题',
    );
    const darkColors = await opened.page.evaluate(() => ({
      toolbar: getComputedStyle(document.querySelector('.toolbar')).backgroundColor,
      grid: getComputedStyle(document.getElementById('gridScroll')).backgroundColor,
    }));
    assert.deepEqual(darkColors, {
      toolbar: 'rgb(13, 17, 23)',
      grid: 'rgb(11, 13, 16)',
    });

    await opened.page.click('#themeBtn');
    await sleep(80);
    const themeRequest = opened.logs.messages
      .filter((message) => message.type === 'setTheme')
      .at(-1);
    assert.equal(themeRequest?.theme, 'light');
    await sendToWebview(opened.page, { type: 'theme', theme: 'light' });
    assert.equal(
      await opened.page.getAttribute('#themeBtn', 'title'),
      '切换到黑色主题',
    );
    const lightColors = await opened.page.evaluate(() => ({
      theme: document.body.dataset.previewTheme,
      hostClass: document.body.classList.contains('vscode-dark'),
      toolbar: getComputedStyle(document.querySelector('.toolbar')).backgroundColor,
      grid: getComputedStyle(document.getElementById('gridScroll')).backgroundColor,
    }));
    assert.deepEqual(lightColors, {
      theme: 'light',
      hostClass: true,
      toolbar: 'rgb(243, 243, 243)',
      grid: 'rgb(255, 255, 255)',
    });
    assertClean('excel-theme', opened.logs);
    await opened.page.close();

    opened = await openPage(wordHostFactory('demo.docx', sample('demo.docx'), 'docx'));
    await opened.page.waitForSelector('.docx-content h1');
    assert.equal(
      await opened.page.getAttribute('#themeBtn', 'title'),
      '切换到白色主题',
    );
    await opened.page.click('#themeBtn');
    await sleep(80);
    assert.ok(
      opened.logs.messages.some(
        (message) => message.type === 'setTheme' && message.theme === 'light',
      ),
    );
    await sendToWebview(opened.page, { type: 'theme', theme: 'light' });
    assert.equal(
      await opened.page.getAttribute('#themeBtn', 'title'),
      '切换到黑色主题',
    );
    assertClean('word-theme', opened.logs);
    await opened.page.close();

    opened = await openPage(excelHostFactory(sample('tall.xlsx')));
    await opened.page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    assert.equal(await opened.page.textContent('#zoomLabel'), '100%');
    const initialScrollHeight = await opened.page.evaluate(
      () => document.getElementById('gridScroll').scrollHeight,
    );
    await opened.page.click('#zoomInBtn');
    await opened.page.click('#zoomInBtn');
    assert.equal(await opened.page.textContent('#zoomLabel'), '120%');
    const zoomed = await opened.page.evaluate(() => ({
      style: parseFloat(document.getElementById('sheetTable').style.getPropertyValue('zoom')),
      scrollHeight: document.getElementById('gridScroll').scrollHeight,
    }));
    assert.equal(zoomed.style, 1.2);
    assert.ok(zoomed.scrollHeight > initialScrollHeight * 1.1);

    // Virtualization and merged rows must keep working at a non-100% scale.
    await opened.page.evaluate(() => {
      document.getElementById('gridScroll').scrollTop = 28 * 1.2 * 2494;
    });
    await opened.page.waitForSelector('td.cell[data-r="2505"][data-c="2"]');
    await opened.page.waitForSelector('td.cell[data-r="2500"][data-c="3"]');

    for (let index = 0; index < 7; index += 1) {
      await opened.page.click('#zoomOutBtn');
    }
    assert.equal(await opened.page.textContent('#zoomLabel'), '50%');
    assert.equal(await opened.page.isDisabled('#zoomOutBtn'), true);
    assert.equal(await opened.page.isDisabled('#zoomInBtn'), false);

    await opened.page.setViewportSize({ width: 640, height: 800 });
    await sleep(200);
    const narrow = await opened.page.evaluate(() => {
      const toolbar = document.querySelector('.toolbar');
      const buttons = Array.from(toolbar.querySelectorAll('button')).filter(
        (button) => getComputedStyle(button).display !== 'none',
      );
      return {
        right: Math.max(...buttons.map((button) => button.getBoundingClientRect().right)),
        toolbarRight: toolbar.getBoundingClientRect().right,
        scrollWidth: toolbar.scrollWidth,
        clientWidth: toolbar.clientWidth,
        themeVisible: getComputedStyle(document.getElementById('themeBtn')).display !== 'none',
        zoomVisible: getComputedStyle(document.getElementById('zoomInBtn')).display !== 'none',
      };
    });
    assert.equal(narrow.themeVisible, true);
    assert.equal(narrow.zoomVisible, true);
    assert.ok(narrow.right <= narrow.toolbarRight + 1, `Excel toolbar overflow at 640px: ${JSON.stringify(narrow)}`);
    assert.ok(narrow.scrollWidth <= narrow.clientWidth + 1, 'Excel toolbar should not scroll at 640px');
    assertClean('excel-zoom', opened.logs);
    await opened.page.close();
    console.log('✓ Black/white theme toggle and Excel zoom');
  }

  async function testWideSheet() {
    const { page, logs } = await openPage(excelHostFactory(sample('wide.xlsx')));
    await page.waitForSelector('#sheetTable:not([hidden]) td.cell');
    assert.match(await page.locator('#sheetNotice').textContent(), /仅显示前 200 列（共 205 列）/);
    assert.equal(await page.locator('#sheetHead .col-head').count(), 200);
    assert.equal(await page.locator('td.cell[data-r="1"][data-c="199"]').count(), 1);
    assert.equal(await page.locator('td.cell[data-r="1"][data-c="200"]').count(), 0);
    await page.screenshot({ path: path.join(screenshotDir, 'excel-wide.png') });
    assertClean('wide', logs);
    await page.close();
    console.log('✓ Wide sheet truncation notice');
  }

  async function testTallSheet() {
    const { page, logs } = await openPage(excelHostFactory(sample('tall.xlsx')));
    await page.waitForSelector('#sheetTable:not([hidden]) td.cell');

    const initial = await page.evaluate(() => ({
      rows: document.querySelectorAll('#sheetBody tr:not(.spacer-row)').length,
      scrollHeight: document.getElementById('gridScroll').scrollHeight,
    }));
    assert.ok(initial.rows < 60, 'tall sheet should render a window of rows');
    assert.ok(initial.scrollHeight > 130000, 'virtual scroll height should cover 5001 rows');

    // Jump into the middle of a 5001-row sheet, where a merged block exists.
    await page.evaluate(() => {
      document.getElementById('gridScroll').scrollTop = 28 * 2494;
    });
    await page.waitForSelector('td.cell[data-r="2505"][data-c="2"]');
    await page.waitForSelector('td.cell[data-r="2500"][data-c="3"]');
    assert.equal(await page.textContent('.row-head[data-r="2500"]'), '2501');
    const merge = page.locator('td.cell[data-r="2500"][data-c="3"]');
    assert.equal(await merge.getAttribute('rowspan'), '2');
    assert.equal(await merge.getAttribute('colspan'), '3');
    assert.equal(await merge.textContent(), '合并区域 D2501:F2502');
    assert.ok((await page.locator('#sheetBody tr:not(.spacer-row)').count()) < 60);

    // Sticky column header stays pinned while the body scrolls.
    const sticky = await page.evaluate(() => {
      const grid = document.getElementById('gridScroll').getBoundingClientRect();
      const head = document.querySelector('.col-head[data-c="2"]').getBoundingClientRect();
      return head.top - grid.top;
    });
    assert.ok(Math.abs(sticky) <= 1.5, `column header is not sticky: offset ${sticky}`);

    await page.locator('td.cell[data-r="2505"][data-c="2"]').click();
    assert.equal(await page.textContent('#cellAddress'), 'C2506');
    assert.equal(await page.textContent('#formulaText'), '25,050');
    assert.equal(await page.locator('td.cell[data-r="2505"][data-c="2"].selected').count(), 1);
    await page.screenshot({ path: path.join(screenshotDir, 'excel-tall.png') });

    await page.evaluate(() => {
      const scroll = document.getElementById('gridScroll');
      scroll.scrollTop = scroll.scrollHeight;
    });
    await page.waitForSelector('td.cell[data-r="5000"][data-c="0"]');
    assert.equal(await page.textContent('td.cell[data-r="5000"][data-c="0"]'), '第 5001 行');
    assert.equal(await page.textContent('.row-head[data-r="5000"]'), '5001');
    assertClean('tall', logs);
    await page.close();
    console.log('✓ Tall sheet virtualization');
  }

  async function testOffsetSheet() {
    const { page, logs } = await openPage(excelHostFactory(sample('tall.xlsx')));
    await page.waitForSelector('.sheet-tab');
    await page.locator('.sheet-tab', { hasText: '偏移起点' }).click();
    await page.waitForSelector('td.cell[data-r="0"][data-c="0"]');

    assert.deepEqual(await page.locator('#sheetHead .col-head').allTextContents(), ['C', 'D', 'E']);
    assert.deepEqual(await page.locator('#sheetBody .row-head').allTextContents(), [
      '5',
      '6',
      '7',
      '8',
    ]);
    assert.equal(await page.textContent('#sheetRange'), 'C5:E8');
    await page.locator('td.cell[data-r="0"][data-c="0"]').click();
    assert.equal(await page.textContent('#cellAddress'), 'C5');
    assert.equal(await page.textContent('#formulaText'), '项目');
    await page.locator('td.cell[data-r="3"][data-c="2"]').click();
    assert.equal(await page.textContent('#cellAddress'), 'E8');
    assert.equal(await page.textContent('#formulaText'), '20,800.00');
    await page.screenshot({ path: path.join(screenshotDir, 'excel-offset.png') });
    assertClean('offset', logs);
    await page.close();
    console.log('✓ Offset start row/column labels');
  }

  async function testLargeSheet() {
    const { page, logs } = await openPage(excelHostFactory(sample('large.xlsx')));
    await page.waitForFunction(
      () => document.getElementById('gridState')?.textContent?.includes('超过预览上限'),
    );
    const stateText = await page.locator('#gridState').textContent();
    assert.match(stateText, /200,000/);
    assert.match(stateText, /超限工作表/);
    assert.equal(await page.isVisible('#sheetTable'), false);
    assert.equal(await page.isVisible('#openDefaultBtn'), true);
    await page.screenshot({ path: path.join(screenshotDir, 'excel-large-error.png') });
    assertClean('large', logs);
    await page.close();
    console.log('✓ Oversized sheet error state');
  }

  async function testTopLevelError() {
    const filePath = sample('demo.docx');
    const info = makeInfo('broken.docx', 'docx', 'word', filePath);
    const { page, logs } = await openPage((post) => {
      return {
        async handle(message) {
          if (message.type === 'ready' || message.type === 'reload') {
            await post({ type: 'meta', info });
            await post({
              type: 'error',
              message: '无法解析此 Word 文档，文件可能已损坏或格式不受支持。',
              detail: 'Error: End of central directory record signature not found',
            });
          }
        },
      };
    });
    await page.waitForSelector('#wordState.state-error');
    assert.match(await page.locator('#wordState').textContent(), /无法预览此文件/);
    assert.match(await page.locator('#wordState').textContent(), /技术详情/);
    assert.equal(await page.isVisible('#openDefaultBtn'), true);
    await page.screenshot({ path: path.join(screenshotDir, 'word-error.png') });
    assertClean('error', logs);
    await page.close();
    console.log('✓ Top-level error state');
  }

  await testWord();
  await testLegacyDoc();
  await testWordSanitization();
    await testWordDiffHighlight();
    await testWordScrollSync();
    await testExcel();
    await testExcelDiffHighlight();
    await testFormattingDiff();
    await testExcelScrollSync();
  await testVersionBadges();
  await testDiffReveal();
  await testThemeAndZoom();
  await testWideSheet();
  await testTallSheet();
  await testOffsetSheet();
  await testLargeSheet();
  await testTopLevelError();

  await browser.close();
  await new Promise((resolve) => server.close(resolve));
  console.log('All webview UI checks passed.');
}

main().catch(async (error) => {
  console.error(error);
  process.exit(1);
});
