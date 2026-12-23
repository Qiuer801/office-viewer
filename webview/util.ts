import { PreviewTheme } from '../src/shared/types';

export function escapeHtml(value: string): string {
  return value.replace(/[&<>"']/g, (char) => {
    switch (char) {
      case '&':
        return '&amp;';
      case '<':
        return '&lt;';
      case '>':
        return '&gt;';
      case '"':
        return '&quot;';
      default:
        return '&#39;';
    }
  });
}

export function formatTemplate(
  template: string,
  values: Record<string, string | number>,
): string {
  return template.replace(/\{(\w+)\}/g, (match, key: string) => {
    const value = values[key];
    return value === undefined ? match : String(value);
  });
}

export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) {
    return '';
  }
  if (bytes < 1024) {
    return `${bytes} B`;
  }
  const units = ['KB', 'MB', 'GB'];
  let value = bytes / 1024;
  let unit = 0;
  while (value >= 1024 && unit < units.length - 1) {
    value /= 1024;
    unit += 1;
  }
  const rounded = value >= 100 ? Math.round(value) : Math.round(value * 10) / 10;
  return `${rounded} ${units[unit]}`;
}

export function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

export function detectHostTheme(): PreviewTheme {
  const body = document.body;
  return body.classList.contains('vscode-dark') ||
    body.classList.contains('vscode-high-contrast')
    ? 'dark'
    : 'light';
}

export function applyPreviewTheme(theme: PreviewTheme): void {
  document.body.dataset.previewTheme = theme;
}

export function applyVersionAccent(root: HTMLElement, accent: string | undefined): void {
  if (accent) {
    root.style.setProperty('--version-accent', accent);
    root.style.setProperty('--version-accent-foreground', '#ffffff');
  } else {
    root.style.removeProperty('--version-accent');
    root.style.removeProperty('--version-accent-foreground');
  }
}

/** Zero-based column index → Excel column label (0 → A, 26 → AA). */
export function columnName(index: number): string {
  let name = '';
  let current = index;
  while (current >= 0) {
    name = String.fromCharCode(65 + (current % 26)) + name;
    current = Math.floor(current / 26) - 1;
  }
  return name;
}

export function cellAddress(absoluteRow: number, absoluteCol: number): string {
  return `${columnName(absoluteCol)}${absoluteRow + 1}`;
}

export function normalizeExternalUrl(raw: string): string | undefined {
  try {
    const url = new URL(raw);
    if (url.protocol === 'http:' || url.protocol === 'https:' || url.protocol === 'mailto:') {
      return raw;
    }
  } catch {
    // Not a valid absolute URL.
  }
  return undefined;
}

export function isSingleSheet(count: number): boolean {
  return count === 1;
}
