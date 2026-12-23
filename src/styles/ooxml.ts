import * as path from 'path';
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';

export const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const RELATIONSHIP_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const OFFICE_RELATIONSHIP_NS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export type WordThemeColorName =
  | 'dark1'
  | 'light1'
  | 'dark2'
  | 'light2'
  | 'accent1'
  | 'accent2'
  | 'accent3'
  | 'accent4'
  | 'accent5'
  | 'accent6'
  | 'hyperlink'
  | 'followedHyperlink'
  | 'text1'
  | 'background1'
  | 'text2'
  | 'background2';

export interface ThemeFontSlot {
  latin?: string;
  eastAsia?: string;
  complex?: string;
  scripts: Map<string, string>;
}

export interface OfficeTheme {
  colors: Map<string, string>;
  major: ThemeFontSlot;
  minor: ThemeFontSlot;
}

/**
 * Excel maps its numeric `theme` color indexes in this order
 * (background 1, text 1, background 2, text 2, accents, links).
 */
export const EXCEL_THEME_COLOR_KEYS = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const;

export function parseXml(value: string): Document {
  return new DOMParser({
    errorHandler: {
      warning: () => undefined,
      error: () => undefined,
      fatalError: () => undefined,
    },
  }).parseFromString(value, 'application/xml');
}

export function localName(element: Element): string {
  return element.localName ?? element.nodeName.split(':').pop() ?? element.nodeName;
}

export function childElements(parent: Element): Element[] {
  const result: Element[] = [];
  for (let child = parent.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1) {
      result.push(child as Element);
    }
  }
  return result;
}

export function descendants(parent: Element, namespace: string, tag: string): Element[] {
  return Array.from(parent.getElementsByTagNameNS(namespace, tag));
}

export function child(
  parent: Element,
  namespace: string,
  tag: string,
): Element | undefined {
  return childElements(parent).find(
    (element) => element.namespaceURI === namespace && localName(element) === tag,
  );
}

export function wordAttr(element: Element, name: string): string | undefined {
  const qualified = element.getAttribute(`w:${name}`);
  if (qualified !== null && qualified !== '') {
    return qualified;
  }
  const namespaced = element.getAttributeNS(WORD_NS, name);
  return namespaced !== null && namespaced !== '' ? namespaced : undefined;
}

export function attr(element: Element, name: string): string | undefined {
  const value = element.getAttribute(name);
  return value !== null && value !== '' ? value : undefined;
}

export function normalizeHexColor(value: string | undefined): string | undefined {
  if (!value) {
    return undefined;
  }
  let hex = value.trim().replace(/^#/, '');
  if (hex.length === 8) {
    hex = hex.slice(2);
  }
  if (!/^[0-9a-f]{6}$/i.test(hex)) {
    return undefined;
  }
  return hex.toUpperCase();
}

export function normalizeFontName(value: string | undefined): string | undefined {
  const trimmed = value?.trim();
  return trimmed ? trimmed.toLocaleLowerCase() : undefined;
}

export function applyColorTint(hex: string, requestedTint: number): string {
  const normalized = normalizeHexColor(hex);
  const tint = Math.max(-1, Math.min(1, requestedTint));
  if (!normalized || tint === 0) {
    return normalized ?? hex.toUpperCase();
  }

  const r = parseInt(normalized.slice(0, 2), 16) / 255;
  const g = parseInt(normalized.slice(2, 4), 16) / 255;
  const b = parseInt(normalized.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;

  if (max !== min) {
    const delta = max - min;
    s = l > 0.5 ? delta / (2 - max - min) : delta / (max + min);
    if (max === r) {
      h = (g - b) / delta + (g < b ? 6 : 0);
    } else if (max === g) {
      h = (b - r) / delta + 2;
    } else {
      h = (r - g) / delta + 4;
    }
    h /= 6;
  }

  l = tint < 0 ? l * (1 + tint) : l + (1 - l) * tint;

  const channel = (p: number, q: number, t: number): number => {
    let value = t;
    if (value < 0) {
      value += 1;
    }
    if (value > 1) {
      value -= 1;
    }
    if (value < 1 / 6) {
      return p + (q - p) * 6 * value;
    }
    if (value < 1 / 2) {
      return q;
    }
    if (value < 2 / 3) {
      return p + (q - p) * (2 / 3 - value) * 6;
    }
    return p;
  };

  let rr = l;
  let gg = l;
  let bb = l;
  if (s !== 0) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    rr = channel(p, q, h + 1 / 3);
    gg = channel(p, q, h);
    bb = channel(p, q, h - 1 / 3);
  }

  const toHex = (value: number): string =>
    Math.round(Math.max(0, Math.min(1, value)) * 255)
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `${toHex(rr)}${toHex(gg)}${toHex(bb)}`;
}

export async function loadZip(buffer: Buffer): Promise<JSZip> {
  return JSZip.loadAsync(buffer);
}

export async function readZipText(
  zip: JSZip,
  zipPath: string,
): Promise<string | undefined> {
  const entry = zip.file(zipPath);
  return entry ? entry.async('string') : undefined;
}

export function resolveZipTarget(baseDir: string, target: string): string {
  const normalizedTarget = target.replace(/\\/g, '/');
  if (normalizedTarget.startsWith('/')) {
    return path.posix.normalize(normalizedTarget.replace(/^\/+/, ''));
  }
  return path.posix.normalize(path.posix.join(baseDir.replace(/\\/g, '/'), normalizedTarget));
}

export async function readOfficeTheme(
  zip: JSZip,
  themePath = 'xl/theme/theme1.xml',
): Promise<OfficeTheme | undefined> {
  const xml = await readZipText(zip, themePath);
  if (!xml) {
    return undefined;
  }

  const document = parseXml(xml);
  const root = document.documentElement;
  if (!root) {
    return undefined;
  }

  const colors = new Map<string, string>();
  const colorScheme = descendants(root, DRAWING_NS, 'clrScheme')[0];
  if (colorScheme) {
    for (const schemeColor of childElements(colorScheme)) {
      const name = localName(schemeColor);
      const color = readDrawingColor(schemeColor);
      if (color) {
        colors.set(name, color);
      }
    }
  }

  const fontScheme = descendants(root, DRAWING_NS, 'fontScheme')[0];
  const major = fontScheme ? readThemeFonts(child(fontScheme, DRAWING_NS, 'majorFont')) : emptyFontSlot();
  const minor = fontScheme ? readThemeFonts(child(fontScheme, DRAWING_NS, 'minorFont')) : emptyFontSlot();

  return { colors, major, minor };
}

export function themeTypeface(
  theme: OfficeTheme | undefined,
  scheme: 'major' | 'minor',
  kind: 'latin' | 'eastAsia' | 'complex',
): string | undefined {
  const slot = theme?.[scheme];
  if (!slot) {
    return undefined;
  }
  if (kind === 'latin') {
    return slot.latin;
  }
  if (kind === 'eastAsia') {
    return slot.eastAsia;
  }
  return slot.complex;
}

export function wordThemeColorKey(name: string): string | undefined {
  switch (name) {
    case 'dark1':
    case 'text1':
      return 'dk1';
    case 'light1':
    case 'background1':
      return 'lt1';
    case 'dark2':
    case 'text2':
      return 'dk2';
    case 'light2':
    case 'background2':
      return 'lt2';
    case 'hyperlink':
      return 'hlink';
    case 'followedHyperlink':
      return 'folHlink';
    case 'accent1':
    case 'accent2':
    case 'accent3':
    case 'accent4':
    case 'accent5':
    case 'accent6':
      return name;
    default:
      return undefined;
  }
}

function readDrawingColor(container: Element): string | undefined {
  for (const node of childElements(container)) {
    const tag = localName(node);
    if (tag === 'srgbClr') {
      return normalizeHexColor(attr(node, 'val'));
    }
    if (tag === 'sysClr') {
      const last = normalizeHexColor(attr(node, 'lastClr'));
      if (last) {
        return last;
      }
      switch (attr(node, 'val')) {
        case 'window':
          return 'FFFFFF';
        case 'windowText':
          return '000000';
        default:
          return undefined;
      }
    }
  }
  return undefined;
}

function readThemeFonts(fontElement: Element | undefined): ThemeFontSlot {
  if (!fontElement) {
    return emptyFontSlot();
  }
  const initial = emptyFontSlot();
  const latin = child(fontElement, DRAWING_NS, 'latin');
  const eastAsia = child(fontElement, DRAWING_NS, 'ea');
  const complex = child(fontElement, DRAWING_NS, 'cs');
  initial.latin = latin ? normalizeFontName(attr(latin, 'typeface')) : undefined;
  initial.eastAsia = eastAsia ? normalizeFontName(attr(eastAsia, 'typeface')) : undefined;
  initial.complex = complex ? normalizeFontName(attr(complex, 'typeface')) : undefined;
  for (const script of childElements(fontElement)) {
    if (localName(script) !== 'font') {
      continue;
    }
    const scriptName = attr(script, 'script');
    const typeface = normalizeFontName(attr(script, 'typeface'));
    if (scriptName && typeface) {
      initial.scripts.set(scriptName, typeface);
    }
  }
  return initial;
}

function emptyFontSlot(): ThemeFontSlot {
  return { scripts: new Map() };
}
