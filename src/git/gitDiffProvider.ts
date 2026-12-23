import * as vscode from 'vscode';

export const GIT_DIFF_SCHEME = 'office-git-diff';

/**
 * Serves the generated plain-text representations to VS Code's native diff
 * editor. Each diff invocation uses fresh virtual document URIs, so contents
 * never go stale while old diff tabs remain open.
 */
export class GitDiffContentProvider implements vscode.TextDocumentContentProvider {
  private readonly contents = new Map<string, string>();

  set(uri: vscode.Uri, content: string): void {
    this.contents.set(uri.toString(), content);

    // Keep memory bounded if the user opens many diffs during one session.
    while (this.contents.size > 80) {
      const oldest = this.contents.keys().next().value;
      if (oldest === undefined) {
        break;
      }
      this.contents.delete(oldest);
    }
  }

  provideTextDocumentContent(uri: vscode.Uri): string {
    return this.contents.get(uri.toString()) ?? '';
  }
}
