import * as vscode from 'vscode';

interface VersionPasswordGroup {
  retainers: number;
  password?: string;
  pending?: Promise<string | undefined>;
}

/**
 * In-memory password sharing for the version tabs of one multi-version
 * comparison. A password is remembered only while at least one version tab
 * from that set is open, and is removed when the last one closes.
 */
export class VersionPasswordStore implements vscode.Disposable {
  private readonly groups = new Map<string, VersionPasswordGroup>();
  private disposed = false;

  retain(key: string): void {
    if (this.disposed) {
      return;
    }
    const group = this.groups.get(key);
    if (group) {
      group.retainers += 1;
    } else {
      this.groups.set(key, { retainers: 1 });
    }
  }

  release(key: string): void {
    const group = this.groups.get(key);
    if (!group) {
      return;
    }
    group.retainers -= 1;
    if (group.retainers <= 0) {
      this.groups.delete(key);
    }
  }

  get(key: string): string | undefined {
    return this.groups.get(key)?.password;
  }

  set(key: string, password: string): void {
    const group = this.groups.get(key);
    if (group) {
      group.password = password;
    }
  }

  /**
   * Starts a password prompt, or joins the prompt already pending for this
   * version set. The entered password is cached immediately so a version tab
   * that starts loading after the prompt resolves does not ask again.
   */
  request(key: string, prompt: () => Promise<string | undefined>): Promise<string | undefined> {
    if (this.disposed) {
      return prompt();
    }
    const group = this.groups.get(key);
    if (!group) {
      return prompt();
    }
    if (group.pending) {
      return group.pending;
    }

    let pending!: Promise<string | undefined>;
    pending = (async () => {
      try {
        const password = await prompt();
        if (password !== undefined) {
          group.password = password;
        }
        return password;
      } finally {
        if (group.pending === pending) {
          group.pending = undefined;
        }
      }
    })();
    group.pending = pending;
    return pending;
  }

  dispose(): void {
    this.disposed = true;
    this.groups.clear();
  }
}
