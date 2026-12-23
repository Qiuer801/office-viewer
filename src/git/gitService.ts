import { execFile } from 'child_process';
import { promises as fsPromises } from 'fs';
import * as path from 'path';
import * as vscode from 'vscode';

const MAX_GIT_OUTPUT = 128 * 1024 * 1024;
const LFS_POINTER =
  /^version https:\/\/git-lfs\.github\.com\/spec\/v1\r?\noid sha256:([0-9a-f]{64})\r?\n/;

export class GitNotFoundError extends Error {
  constructor() {
    super('Git executable was not found.');
    this.name = 'GitNotFoundError';
  }
}

export class NotGitRepositoryError extends Error {
  constructor() {
    super('Not a Git repository.');
    this.name = 'NotGitRepositoryError';
  }
}

export class NoGitHeadError extends Error {
  constructor() {
    super('The Git repository has no HEAD.');
    this.name = 'NoGitHeadError';
  }
}

export class GitCommandError extends Error {
  constructor(
    message: string,
    readonly stderr = '',
  ) {
    super(message);
    this.name = 'GitCommandError';
  }
}

interface GitResult {
  exitCode: number;
  stdout: Buffer;
  stderr: string;
}

export interface HeadVersion {
  exists: boolean;
  bytes: Buffer;
}

export interface GitFileCommit {
  hash: string;
  shortHash: string;
  timestamp: number;
  date: string;
  author: string;
  subject: string;
}

export interface GitFileVersions {
  root: string;
  relativePath: string;
  indexAvailable: boolean;
  headHash?: string;
  hasLocalChanges: boolean;
  commits: GitFileCommit[];
}

function gitExecutable(): string {
  const configured = vscode.workspace.getConfiguration('git').get<unknown>('path');
  if (typeof configured === 'string') {
    const trimmed = configured.trim();
    if (trimmed && trimmed !== 'git') {
      return trimmed;
    }
  }
  return 'git';
}

function toBuffer(value: unknown): Buffer {
  if (Buffer.isBuffer(value)) {
    return value;
  }
  if (value instanceof Uint8Array) {
    return Buffer.from(value);
  }
  if (typeof value === 'string') {
    return Buffer.from(value, 'utf8');
  }
  return Buffer.alloc(0);
}

function text(value: unknown): string {
  return toBuffer(value).toString('utf8').trim();
}

async function runGit(args: string[], cwd: string): Promise<GitResult> {
  try {
    const stdout = await new Promise<Buffer>((resolve, reject) => {
      execFile(
        gitExecutable(),
        ['-C', cwd, ...args],
        {
          encoding: 'buffer',
          maxBuffer: MAX_GIT_OUTPUT,
          windowsHide: true,
        },
        (error, commandStdout, commandStderr) => {
          if (error) {
            reject(
              Object.assign(error, {
                gitStdout: commandStdout,
                gitStderr: commandStderr,
              }),
            );
            return;
          }
          resolve(toBuffer(commandStdout));
        },
      );
    });

    return { exitCode: 0, stdout, stderr: '' };
  } catch (error) {
    const failure = error as NodeJS.ErrnoException & {
      gitStdout?: unknown;
      gitStderr?: unknown;
      code?: string | number;
    };

    if (failure.code === 'ENOENT') {
      throw new GitNotFoundError();
    }
    if (failure.code === 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER') {
      throw new GitCommandError('Git output exceeded the maximum supported size.');
    }
    if (typeof failure.code !== 'number') {
      throw new GitCommandError(failure.message || 'Failed to start Git.');
    }

    return {
      exitCode: failure.code,
      stdout: toBuffer(failure.gitStdout),
      stderr: text(failure.gitStderr) || text(failure.message),
    };
  }
}

/**
 * Finds the repository that contains `filePath` by asking Git itself. This
 * handles nested repositories and Windows drive-letter casing correctly.
 */
export async function findGitRoot(filePath: string): Promise<string> {
  const result = await runGit(['rev-parse', '--show-toplevel'], path.dirname(filePath));
  if (result.exitCode !== 0) {
    if (/not a git repository/i.test(result.stderr)) {
      throw new NotGitRepositoryError();
    }
    throw new GitCommandError(result.stderr || 'git rev-parse failed.');
  }

  const root = text(result.stdout);
  if (!root) {
    throw new NotGitRepositoryError();
  }
  return path.resolve(root);
}

export function toGitRelativePath(root: string, filePath: string): string {
  const relative = path.relative(root, filePath);
  if (!relative || relative.startsWith('..') || path.isAbsolute(relative)) {
    throw new NotGitRepositoryError();
  }
  return relative.split(path.sep).join('/');
}

/**
 * Reads `HEAD:<relativePath>` as raw bytes. A missing file in HEAD (an
 * untracked or newly added path) returns `exists: false`; repositories without
 * any commit raise NoGitHeadError.
 */
export async function readHeadVersion(root: string, relativePath: string): Promise<HeadVersion> {
  const head = await runGit(['rev-parse', '--verify', '--quiet', 'HEAD'], root);
  if (head.exitCode !== 0) {
    throw new NoGitHeadError();
  }

  const spec = `HEAD:${relativePath}`;
  const present = await runGit(['cat-file', '-e', spec], root);
  if (present.exitCode !== 0) {
    return { exists: false, bytes: Buffer.alloc(0) };
  }

  const show = await runGit(['show', '--no-textconv', spec], root);
  if (show.exitCode !== 0) {
    throw new GitCommandError(show.stderr || 'git show failed.', show.stderr);
  }

  return { exists: true, bytes: await resolveLfsContent(root, show.stdout) };
}

/**
 * Reads the binary content behind a `git:` URI produced by the built-in Git
 * extension. The built-in provider runs `git show --textconv`, which turns
 * documents with a `diff=astextplain` attribute into text and makes them
 * unreadable for our parser, so Office previews read the raw blob here.
 */
export async function readGitUriBytes(uri: vscode.Uri): Promise<Buffer | undefined> {
  let query: { path?: unknown; ref?: unknown; submoduleOf?: unknown };
  try {
    query = JSON.parse(uri.query) as typeof query;
  } catch {
    return undefined;
  }

  if (
    typeof query.path !== 'string' ||
    typeof query.ref !== 'string' ||
    typeof query.submoduleOf === 'string'
  ) {
    return undefined;
  }

  return readGitRevisionBytes(query.path, query.ref);
}

/**
 * Reads a file from a Git revision as raw bytes. A ref of `""` means the
 * index, `"~"` is the Git extension's working-tree base ref, and any other
 * value is passed to Git as a revision.
 */
export async function readGitRevisionBytes(
  filePath: string,
  ref: string,
): Promise<Buffer | undefined> {
  if (!path.isAbsolute(filePath) || ref.startsWith('-')) {
    return undefined;
  }

  let root: string;
  let relativePath: string;
  try {
    root = await findGitRoot(filePath);
    relativePath = toGitRelativePath(root, filePath);
  } catch {
    return undefined;
  }

  let spec: string;
  if (ref === '~') {
    const staged = await runGit(['diff', '--cached', '--quiet', '--', relativePath], root);
    if (staged.exitCode !== 0 && staged.exitCode !== 1) {
      return undefined;
    }
    spec = staged.exitCode === 1 ? `:${relativePath}` : `HEAD:${relativePath}`;
  } else if (ref === '') {
    spec = `:${relativePath}`;
  } else if (/^~\d$/.test(ref)) {
    spec = `:${ref.slice(-1)}:${relativePath}`;
  } else {
    spec = `${ref}:${relativePath}`;
  }

  const show = await runGit(['show', '--no-textconv', spec], root);
  return show.exitCode === 0 ? resolveLfsContent(root, show.stdout) : undefined;
}

/**
 * Lists the local Git states available for a file: the index, plus recent
 * commits from any ref that changed the file at its current path. History
 * stops at renames so every returned commit can be read using the same path.
 */
export async function listGitFileVersions(
  filePath: string,
  maxCommits = 40,
): Promise<GitFileVersions> {
  const root = await findGitRoot(filePath);
  const relativePath = toGitRelativePath(root, filePath);

  const indexCheck = await runGit(['cat-file', '-e', `:${relativePath}`], root);
  const indexAvailable = indexCheck.exitCode === 0;
  const headResult = await runGit(['rev-parse', '--verify', '--quiet', 'HEAD'], root);
  const headHash = headResult.exitCode === 0 ? text(headResult.stdout) : undefined;
  const status = await runGit(['status', '--porcelain=v1', '--', relativePath], root);
  const hasLocalChanges =
    status.exitCode !== 0 || status.stdout.toString('utf8').trim().length > 0;
  const limit = Math.max(1, Math.min(200, maxCommits));
  const log = await runGit(
    [
      'log',
      '--all',
      '--format=%H%x1f%h%x1f%ct%x1f%cs%x1f%an%x1f%s%x1e',
      `--max-count=${limit}`,
      '--',
      relativePath,
    ],
    root,
  );

  const commits: GitFileCommit[] = [];
  if (log.exitCode === 0) {
    for (const raw of log.stdout.toString('utf8').split('\x1e')) {
      const record = raw.replace(/^\r?\n+/, '').replace(/\r?\n+$/, '');
      if (!record) {
        continue;
      }
      const fields = record.split('\x1f');
      if (fields.length < 6) {
        continue;
      }
      const hash = fields[0];
      const shortHash = fields[1];
      const timestamp = Number(fields[2]);
      const date = fields[3];
      const author = fields[4];
      const subject = fields.slice(5).join('\x1f');
      if (!hash || !shortHash) {
        continue;
      }
      commits.push({
        hash,
        shortHash,
        timestamp: Number.isFinite(timestamp) ? timestamp : 0,
        date,
        author,
        subject,
      });
    }
  }

  return { root, relativePath, indexAvailable, headHash, hasLocalChanges, commits };
}

/**
 * Reads file bytes for both regular files and read-only Git revisions.
 */
export async function readVersionedBytes(uri: vscode.Uri): Promise<Uint8Array> {
  if (uri.scheme === 'git') {
    const bytes = await readGitUriBytes(uri);
    if (!bytes) {
      throw new GitCommandError(`Unable to read ${uri.toString()}.`);
    }
    return bytes;
  }
  return vscode.workspace.fs.readFile(uri);
}

/**
 * Raw Git blobs for files tracked by Git LFS are small pointer files. Use the
 * object already available in the local LFS cache when present; never fetch.
 */
async function resolveLfsContent(root: string, bytes: Buffer): Promise<Buffer> {
  if (bytes.length > 1024) {
    return bytes;
  }

  const match = LFS_POINTER.exec(bytes.toString('utf8'));
  if (!match) {
    return bytes;
  }

  const commonDirResult = await runGit(['rev-parse', '--git-common-dir'], root);
  if (commonDirResult.exitCode !== 0) {
    return bytes;
  }

  const commonDir = path.resolve(root, text(commonDirResult.stdout));
  const oid = match[1];
  try {
    return await fsPromises.readFile(
      path.join(commonDir, 'lfs', 'objects', oid.slice(0, 2), oid.slice(2, 4), oid),
    );
  } catch {
    return bytes;
  }
}
