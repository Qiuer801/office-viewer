import * as path from 'path';
import * as vscode from 'vscode';

export const VERSION_SCHEME = 'office-viewer-version';

export type VersionSource = 'working' | 'index' | 'commit';

export interface VersionUriData {
  /** Schema version for the serialized query. */
  v: 1;
  /** Absolute path of the real file on disk. */
  path: string;
  /** Original display file name. */
  name: string;
  kind: VersionSource;
  /** Commit SHA for commit versions. */
  ref?: string;
  /** Short localized version label. */
  label: string;
  /** Optional longer label used for the editor tab and window title. */
  windowLabel?: string;
  /** Longer localized description used in tooltips. */
  detail?: string;
  /** Identifier shared by all versions opened in one comparison. */
  set: string;
  /** Order within the comparison, from oldest to newest. */
  order: number;
  count: number;
  base: boolean;
}

const INVALID_TAG = /[\\/:*?"<>|\u0000-\u001f]+/g;

export function createVersionUri(data: Omit<VersionUriData, 'v'>): vscode.Uri {
  const parsed = path.parse(data.path);
  const tag = sanitizeTag(data.windowLabel ?? data.label);
  const suffix = ` (${tag})${parsed.ext}`;
  const maxBaseLength = Math.max(12, 200 - suffix.length);
  const base =
    parsed.name.length > maxBaseLength
      ? `${parsed.name.slice(0, Math.max(1, maxBaseLength - 1))}…`
      : parsed.name;

  return vscode.Uri.from({
    scheme: VERSION_SCHEME,
    path: `/${base}${suffix}`,
    query: JSON.stringify({ ...data, v: 1 }),
  });
}

export function parseVersionUri(uri: vscode.Uri): VersionUriData | undefined {
  if (uri.scheme !== VERSION_SCHEME) {
    return undefined;
  }

  let parsed: Partial<VersionUriData>;
  try {
    parsed = JSON.parse(uri.query) as Partial<VersionUriData>;
  } catch {
    return undefined;
  }

  if (
    parsed.v !== 1 ||
    typeof parsed.path !== 'string' ||
    !path.isAbsolute(parsed.path) ||
    typeof parsed.name !== 'string' ||
    (parsed.kind !== 'working' && parsed.kind !== 'index' && parsed.kind !== 'commit') ||
    typeof parsed.label !== 'string' ||
    typeof parsed.set !== 'string' ||
    !Number.isFinite(parsed.order) ||
    !Number.isFinite(parsed.count)
  ) {
    return undefined;
  }

  if (parsed.kind === 'commit' && typeof parsed.ref !== 'string') {
    return undefined;
  }

  return {
    v: 1,
    path: parsed.path,
    name: parsed.name,
    kind: parsed.kind,
    ref: typeof parsed.ref === 'string' ? parsed.ref : undefined,
    label: parsed.label,
    windowLabel: typeof parsed.windowLabel === 'string' ? parsed.windowLabel : undefined,
    detail: typeof parsed.detail === 'string' ? parsed.detail : undefined,
    set: parsed.set,
    order: parsed.order as number,
    count: parsed.count as number,
    base: parsed.base === true,
  };
}

function sanitizeTag(label: string): string {
  const cleaned = label
    .replace(INVALID_TAG, '-')
    .replace(/\s+/g, ' ')
    .replace(/\.+$/g, '')
    .trim();
  return (cleaned || 'version').slice(0, 80);
}
