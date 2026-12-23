import { icons } from './icons';
import { Labels } from '../src/shared/types';

export interface StateActions {
  onOpenDefault: () => void;
  onRetry: () => void;
}

export function renderLoadingState(container: HTMLElement, label: string): void {
  container.hidden = false;
  container.classList.remove('state-error');
  const wrapper = document.createElement('div');
  wrapper.className = 'state-content';

  const spinner = document.createElement('span');
  spinner.className = 'spinner';
  spinner.setAttribute('aria-hidden', 'true');

  const message = document.createElement('div');
  message.className = 'state-message';
  message.textContent = label;

  wrapper.append(spinner, message);
  container.replaceChildren(wrapper);
}

export function renderEmptyState(
  container: HTMLElement,
  message: string,
  labels: Labels,
  actions?: StateActions,
): void {
  const wrapper = document.createElement('div');
  wrapper.className = 'state-content';

  const icon = document.createElement('div');
  icon.className = 'state-icon empty';
  icon.innerHTML = icons.info;

  const title = document.createElement('div');
  title.className = 'state-title';
  title.textContent = message;

  wrapper.append(icon, title);

  if (actions) {
    const buttonRow = document.createElement('div');
    buttonRow.className = 'state-actions';
    buttonRow.append(
      createActionButton(labels.retry, icons.reload, false, actions.onRetry),
      createActionButton(labels.openExternal, icons.external, true, actions.onOpenDefault),
    );
    wrapper.append(buttonRow);
  }
  container.hidden = false;
  container.classList.remove('state-error');
  container.replaceChildren(wrapper);
}

export function renderErrorState(
  container: HTMLElement,
  message: string,
  detail: string | undefined,
  labels: Labels,
  actions: StateActions,
): void {
  const wrapper = document.createElement('div');
  wrapper.className = 'state-content';

  const icon = document.createElement('div');
  icon.className = 'state-icon error';
  icon.innerHTML = icons.alert;

  const title = document.createElement('div');
  title.className = 'state-title';
  title.textContent = labels.errorTitle;

  const messageEl = document.createElement('div');
  messageEl.className = 'state-message';
  messageEl.textContent = message;

  const buttonRow = document.createElement('div');
  buttonRow.className = 'state-actions';
  buttonRow.append(
    createActionButton(labels.retry, icons.reload, false, actions.onRetry),
    createActionButton(labels.openExternal, icons.external, true, actions.onOpenDefault),
  );

  wrapper.append(icon, title, messageEl);

  if (detail && detail.trim()) {
    const details = document.createElement('details');
    details.className = 'state-details';
    const summary = document.createElement('summary');
    summary.textContent = labels.technicalDetails;
    const pre = document.createElement('pre');
    pre.textContent = detail;
    details.append(summary, pre);
    wrapper.append(details);
  }

  wrapper.append(buttonRow);
  container.hidden = false;
  container.classList.add('state-error');
  container.replaceChildren(wrapper);
}

export function hideState(container: HTMLElement): void {
  container.hidden = true;
  container.replaceChildren();
}

function createActionButton(
  label: string,
  icon: string,
  primary: boolean,
  onClick: () => void,
): HTMLButtonElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = primary ? 'btn primary' : 'btn';
  button.title = label;
  button.innerHTML = `${icon}<span>${label}</span>`;
  button.addEventListener('click', onClick);
  return button;
}
