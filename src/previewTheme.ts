import * as vscode from 'vscode';
import { PreviewTheme } from './shared/types';

const THEME_STATE_KEY = 'officeViewer.previewTheme';

/**
 * One preference shared by every Office preview in this extension host. Until
 * the user presses the theme button, the effective theme follows VS Code's
 * active color theme; the first explicit choice is persisted in globalState.
 */
export class PreviewThemeController implements vscode.Disposable {
  private readonly listeners = new Set<(theme: PreviewTheme) => void>();
  private readonly hostThemeSubscription: vscode.Disposable | undefined;
  private preference: PreviewTheme | undefined;
  private current: PreviewTheme;

  constructor(private readonly state?: vscode.Memento) {
    const stored = state?.get<unknown>(THEME_STATE_KEY);
    this.preference = normalizeTheme(stored);
    this.current = this.preference ?? hostTheme();

    if (typeof vscode.window.onDidChangeActiveColorTheme === 'function') {
      this.hostThemeSubscription = vscode.window.onDidChangeActiveColorTheme((colorTheme) => {
        if (this.preference) {
          return;
        }
        this.apply(themeFromColorThemeKind(colorTheme.kind));
      });
    }
  }

  get theme(): PreviewTheme {
    return this.current;
  }

  subscribe(listener: (theme: PreviewTheme) => void): vscode.Disposable {
    this.listeners.add(listener);
    return {
      dispose: () => {
        this.listeners.delete(listener);
      },
    };
  }

  set(theme: PreviewTheme): void {
    if (theme !== 'light' && theme !== 'dark') {
      return;
    }
    this.preference = theme;
    if (this.state) {
      void Promise.resolve(this.state.update(THEME_STATE_KEY, theme)).catch(() => {
        // The preview should still switch if persisting the preference fails.
      });
    }
    this.apply(theme);
  }

  dispose(): void {
    this.hostThemeSubscription?.dispose();
    this.listeners.clear();
  }

  private apply(theme: PreviewTheme): void {
    if (this.current === theme) {
      return;
    }
    this.current = theme;
    for (const listener of [...this.listeners]) {
      listener(theme);
    }
  }
}

function normalizeTheme(value: unknown): PreviewTheme | undefined {
  return value === 'light' || value === 'dark' ? value : undefined;
}

function hostTheme(): PreviewTheme {
  const active = (vscode.window as { activeColorTheme?: { kind?: number } }).activeColorTheme;
  return themeFromColorThemeKind(active?.kind);
}

function themeFromColorThemeKind(kind: number | undefined): PreviewTheme {
  // ColorThemeKind.Dark and ColorThemeKind.HighContrast.
  return kind === 2 || kind === 3 ? 'dark' : 'light';
}
