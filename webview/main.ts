import './style.css';
import { ExcelView } from './excelView';
import { WordView } from './wordView';
import { HostToWebviewMessage, WebviewToHostMessage } from '../src/shared/types';
import { applyPreviewTheme, detectHostTheme } from './util';

interface HostApi {
  postMessage(message: WebviewToHostMessage): void;
}

declare function acquireVsCodeApi(): HostApi;

const host = acquireVsCodeApi();
const post = (message: WebviewToHostMessage): void => {
  host.postMessage(message);
};

const root = document.getElementById('app');
if (!root) {
  throw new Error('Office Viewer: missing #app root element');
}

let view: WordView | ExcelView | undefined;

window.addEventListener('message', (event: MessageEvent) => {
  const message = event.data as HostToWebviewMessage | undefined;
  if (!message || typeof message !== 'object') {
    return;
  }

  switch (message.type) {
    case 'meta': {
      view?.dispose();
      document.documentElement.lang = message.info.locale === 'zh' ? 'zh-CN' : 'en';
      applyPreviewTheme(message.info.theme ?? detectHostTheme());
      view =
        message.info.kind === 'word'
          ? new WordView(root, message.info, post)
          : new ExcelView(root, message.info, post);
      break;
    }
    case 'theme':
      applyPreviewTheme(message.theme);
      view?.setTheme(message.theme);
      break;
    case 'word':
      if (view instanceof WordView) {
        view.setContent(message);
      }
      break;
    case 'workbook':
      if (view instanceof ExcelView) {
        view.onWorkbook(message);
      }
      break;
    case 'sheet':
      if (view instanceof ExcelView) {
        view.onSheet(message);
      }
      break;
    case 'sheetError':
      if (view instanceof ExcelView) {
        view.onSheetError(message.index, message.message);
      }
      break;
    case 'nativeDiff':
      if (message.kind === 'word' && view instanceof WordView) {
        view.applyDiff(message);
      } else if (message.kind === 'excel' && view instanceof ExcelView) {
        view.applyDiff(message);
      }
      break;
    case 'syncScroll':
      if (message.kind === 'word' && view instanceof WordView) {
        view.applyScrollSync(message);
      } else if (message.kind === 'excel' && view instanceof ExcelView) {
        view.applyScrollSync(message);
      }
      break;
    case 'syncSheet':
      if (view instanceof ExcelView) {
        view.applySheetSync(message);
      }
      break;
    case 'error':
      if (view) {
        view.showError(message.message, message.detail);
      } else {
        renderFatalError(message.message, message.detail);
      }
      break;
    default:
      break;
  }
});

post({ type: 'ready' });

function renderFatalError(message: string, detail: string | undefined): void {
  const screen = document.createElement('div');
  screen.className = 'fatal-screen';
  const title = document.createElement('div');
  title.className = 'state-title';
  title.textContent = message;
  screen.append(title);
  if (detail) {
    const pre = document.createElement('pre');
    pre.textContent = detail;
    screen.append(pre);
  }
  root?.replaceChildren(screen);
}
