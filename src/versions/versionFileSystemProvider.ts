import { promises as fsPromises } from 'fs';
import * as vscode from 'vscode';
import { readGitRevisionBytes } from '../git/gitService';
import { parseVersionUri } from './versionUri';

/**
 * Serves the read-only virtual files used by multi-version comparisons.
 * Content is read from disk for the working-tree version and from Git for
 * historical versions.
 */
export class VersionFileSystemProvider implements vscode.FileSystemProvider {
  private readonly changeEmitter = new vscode.EventEmitter<vscode.FileChangeEvent[]>();
  readonly onDidChangeFile = this.changeEmitter.event;

  watch(): vscode.Disposable {
    return { dispose() {} };
  }

  async stat(uri: vscode.Uri): Promise<vscode.FileStat> {
    if (!parseVersionUri(uri)) {
      throw vscode.FileSystemError.FileNotFound(uri);
    }
    return {
      type: vscode.FileType.File,
      ctime: 0,
      mtime: 0,
      size: 0,
    };
  }

  readDirectory(uri: vscode.Uri): never {
    throw vscode.FileSystemError.FileNotADirectory(uri);
  }

  createDirectory(uri: vscode.Uri): never {
    throw vscode.FileSystemError.NoPermissions(uri);
  }

  async readFile(uri: vscode.Uri): Promise<Uint8Array> {
    const version = parseVersionUri(uri);
    if (!version) {
      throw vscode.FileSystemError.FileNotFound(uri);
    }

    try {
      if (version.kind === 'working') {
        return await fsPromises.readFile(version.path);
      }
      const ref = version.kind === 'index' ? '' : version.ref;
      if (ref === undefined) {
        throw new Error('Missing Git revision.');
      }
      const bytes = await readGitRevisionBytes(version.path, ref);
      if (!bytes) {
        throw new Error('Git revision not found.');
      }
      return bytes;
    } catch {
      throw vscode.FileSystemError.FileNotFound(uri);
    }
  }

  writeFile(uri: vscode.Uri): never {
    throw vscode.FileSystemError.NoPermissions(uri);
  }

  delete(uri: vscode.Uri): never {
    throw vscode.FileSystemError.NoPermissions(uri);
  }

  rename(uri: vscode.Uri): never {
    throw vscode.FileSystemError.NoPermissions(uri);
  }

  dispose(): void {
    this.changeEmitter.dispose();
  }
}
