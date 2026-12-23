import { createHash } from 'crypto';
import JSZip from 'jszip';
import { XMLSerializer } from '@xmldom/xmldom';
import {
  applyColorTint,
  child,
  childElements,
  descendants,
  localName,
  normalizeFontName,
  normalizeHexColor,
  OfficeTheme,
  parseXml,
  readOfficeTheme,
  readZipText,
  themeTypeface,
  wordAttr,
  wordThemeColorKey,
  WORD_NS,
} from './ooxml';

const W = WORD_NS;
const MARKER_PREFIX = '\uE000OVFMT';
const MARKER_SUFFIX = '\uE001';

const HIGHLIGHT_COLORS: Record<string, string> = {
  yellow: 'FFFF00',
  green: '00FF00',
  cyan: '00FFFF',
  magenta: 'FF00FF',
  blue: '0000FF',
  red: 'FF0000',
  darkBlue: '000080',
  darkCyan: '008080',
  darkGreen: '008000',
  darkMagenta: '800080',
  darkRed: '800000',
  darkYellow: '808000',
  darkGray: '808080',
  lightGray: 'C0C0C0',
  black: '000000',
  white: 'FFFFFF',
  teal: '008080',
  pink: 'FF00FF',
  turquoise: '00FFFF',
  brightGreen: '00FF00',
  violet: '800080',
  gray25: 'C0C0C0',
  gray50: '808080',
};

interface StyleDefinition {
  id: string;
  type: string;
  element: Element;
  basedOn?: string;
}

interface WordStyleContext {
  definitions: Map<string, StyleDefinition>;
  defaults: Map<string, StyleDefinition>;
  chains: Map<string, StyleDefinition[]>;
  documentDefaultsRPr?: Element;
  documentDefaultsPPr?: Element;
  theme?: OfficeTheme;
}

interface FontSlot {
  direct?: string;
  theme?: string;
}

interface RunProperties {
  ascii?: FontSlot;
  hAnsi?: FontSlot;
  eastAsia?: FontSlot;
  complex?: FontSlot;
  size?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: string;
  strike?: boolean;
  caps?: boolean;
  smallCaps?: boolean;
  color?: string;
  highlight?: string | null;
  shading?: string | null;
}

interface RunSegment {
  style: string;
  length: number;
}

export interface WordDiffFormatting {
  buffer: Buffer;
  signatures: Map<number, string>;
}

export async function prepareWordDiffFormatting(
  buffer: Buffer,
): Promise<WordDiffFormatting | undefined> {
  const zip = await JSZip.loadAsync(buffer);
  const documentXml = await readZipText(zip, 'word/document.xml');
  if (!documentXml) {
    return undefined;
  }

  const theme = await readOfficeTheme(zip, 'word/theme/theme1.xml');
  const stylesXml = await readZipText(zip, 'word/styles.xml');
  const context = createStyleContext(stylesXml, theme);
  const document = parseXml(documentXml);
  const root = document.documentElement;
  if (!root) {
    return undefined;
  }
  const body = descendants(root, W, 'body')[0];
  if (!body) {
    return undefined;
  }

  const blocks = collectTopLevelBlocks(body);
  // Markers are appended to existing visible text instead of being added as
  // new runs. Mammoth drops empty paragraphs, so adding a new run to an empty
  // paragraph would shift the top-level HTML block indexes used by the diff.
  const markers: Array<{ textElement: Element; signature: string }> = [];
  for (const block of blocks) {
    const textElement =
      block.kind === 'paragraph'
        ? findVisibleTextElement(block.element)
        : findTableTextElement(block.element);
    if (!textElement) {
      continue;
    }
    markers.push({
      textElement,
      signature:
        block.kind === 'paragraph'
          ? paragraphStyleSignature(block.element, context)
          : tableStyleSignature(block.element, context),
    });
  }

  if (markers.length === 0) {
    return undefined;
  }

  const signatures = new Map<number, string>();
  markers.forEach((marker, index) => {
    signatures.set(
      index,
      createHash('sha1').update(marker.signature).digest('hex'),
    );
    const ownerDocument = marker.textElement.ownerDocument;
    if (ownerDocument) {
      marker.textElement.appendChild(
        ownerDocument.createTextNode(markerText(index)),
      );
    }
  });

  zip.file('word/document.xml', new XMLSerializer().serializeToString(document));
  const marked = await zip.generateAsync({ type: 'nodebuffer' });
  return { buffer: Buffer.from(marked), signatures };
}

export function extractWordMarkerIds(html: string): number[] {
  const result: number[] = [];
  const pattern = /\uE000OVFMT(\d+)\uE001/g;
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(html))) {
    result.push(Number(match[1]));
  }
  return result;
}

export function stripWordMarkers(html: string): string {
  return html.replace(/\uE000OVFMT\d+\uE001/g, '');
}

function markerText(id: number): string {
  return `${MARKER_PREFIX}${id}${MARKER_SUFFIX}`;
}

function collectTopLevelBlocks(
  container: Element,
): Array<{ element: Element; kind: 'paragraph' | 'table' }> {
  const result: Array<{ element: Element; kind: 'paragraph' | 'table' }> = [];
  const visit = (parent: Element): void => {
    for (const element of childElements(parent)) {
      const tag = localName(element);
      if (tag === 'p') {
        result.push({ element, kind: 'paragraph' });
      } else if (tag === 'tbl') {
        result.push({ element, kind: 'table' });
      } else if (tag === 'sdt') {
        const content = childElements(element).find(
          (candidate) => localName(candidate) === 'sdtContent',
        );
        if (content) {
          visit(content);
        }
      } else if (tag === 'customXml' || tag === 'ins' || tag === 'moveTo') {
        visit(element);
      }
    }
  };
  visit(container);
  return result;
}

function findVisibleTextElement(container: Element): Element | undefined {
  let found: Element | undefined;
  const visit = (parent: Element): void => {
    for (const element of childElements(parent)) {
      if (found) {
        return;
      }
      const tag = localName(element);
      if (
        tag === 'pPr' ||
        tag === 'rPr' ||
        tag === 'del' ||
        tag === 'moveFrom' ||
        tag === 'drawing' ||
        tag === 'pict' ||
        tag === 'object' ||
        tag === 'p' ||
        tag === 'tbl'
      ) {
        continue;
      }
      if (tag === 't') {
        if ((element.textContent ?? '').trim()) {
          found = element;
        }
        continue;
      }
      visit(element);
    }
  };
  visit(container);
  return found;
}

function findTableTextElement(table: Element): Element | undefined {
  for (const row of childElements(table)) {
    if (localName(row) !== 'tr') {
      continue;
    }
    for (const cell of childElements(row)) {
      if (localName(cell) !== 'tc') {
        continue;
      }
      for (const block of childElements(cell)) {
        if (localName(block) !== 'p') {
          continue;
        }
        const text = findVisibleTextElement(block);
        if (text) {
          return text;
        }
      }
    }
  }
  return undefined;
}

function createStyleContext(
  stylesXml: string | undefined,
  theme: OfficeTheme | undefined,
): WordStyleContext {
  const context: WordStyleContext = {
    definitions: new Map(),
    defaults: new Map(),
    chains: new Map(),
    theme,
  };
  if (!stylesXml) {
    return context;
  }

  const root = parseXml(stylesXml).documentElement;
  if (!root) {
    return context;
  }

  for (const styleElement of descendants(root, W, 'style')) {
    const id = wordAttr(styleElement, 'styleId');
    if (!id) {
      continue;
    }
    const type = wordAttr(styleElement, 'type') ?? 'paragraph';
    const basedOnElement = child(styleElement, W, 'basedOn');
    const basedOn = basedOnElement ? wordAttr(basedOnElement, 'val') : undefined;
    const definition: StyleDefinition = {
      id,
      type,
      element: styleElement,
      basedOn,
    };
    context.definitions.set(id, definition);
    const defaultValue = wordAttr(styleElement, 'default');
    if (defaultValue === '1' || defaultValue === 'true') {
      context.defaults.set(type, definition);
    }
  }

  if (!context.defaults.has('paragraph')) {
    const normal = context.definitions.get('Normal');
    if (normal) {
      context.defaults.set('paragraph', normal);
    }
  }

  const docDefaults = descendants(root, W, 'docDefaults')[0];
  if (docDefaults) {
    const rPrDefault = child(docDefaults, W, 'rPrDefault');
    const pPrDefault = child(docDefaults, W, 'pPrDefault');
    context.documentDefaultsRPr = rPrDefault ? child(rPrDefault, W, 'rPr') : undefined;
    context.documentDefaultsPPr = pPrDefault ? child(pPrDefault, W, 'pPr') : undefined;
  }

  return context;
}

function styleChain(
  context: WordStyleContext,
  id: string,
  seen = new Set<string>(),
): StyleDefinition[] {
  if (seen.has(id)) {
    return [];
  }
  const cached = context.chains.get(id);
  if (cached) {
    return cached;
  }
  const definition = context.definitions.get(id);
  if (!definition) {
    return [];
  }
  const nextSeen = new Set(seen);
  nextSeen.add(id);
  const chain = definition.basedOn
    ? [...styleChain(context, definition.basedOn, nextSeen), definition]
    : [definition];
  context.chains.set(id, chain);
  return chain;
}

function paragraphStyleChain(
  paragraph: Element,
  context: WordStyleContext,
): StyleDefinition[] {
  const pPr = child(paragraph, W, 'pPr');
  const pStyle = pPr ? child(pPr, W, 'pStyle') : undefined;
  const explicitId = pStyle ? wordAttr(pStyle, 'val') : undefined;
  if (explicitId) {
    const chain = styleChain(context, explicitId);
    if (chain.length > 0) {
      return chain;
    }
  }
  const fallback = context.defaults.get('paragraph');
  return fallback ? styleChain(context, fallback.id) : [];
}

function characterStyleChain(
  rPr: Element | undefined,
  context: WordStyleContext,
): StyleDefinition[] {
  if (!rPr) {
    return [];
  }
  const rStyle = child(rPr, W, 'rStyle');
  const id = rStyle ? wordAttr(rStyle, 'val') : undefined;
  return id ? styleChain(context, id) : [];
}

function resolveRunProperties(
  run: Element,
  paragraphChain: StyleDefinition[],
  context: WordStyleContext,
): RunProperties {
  const properties: RunProperties = {};
  applyRunProperties(properties, context.documentDefaultsRPr, context.theme);
  for (const style of paragraphChain) {
    applyRunProperties(properties, child(style.element, W, 'rPr'), context.theme);
  }
  const directRPr = child(run, W, 'rPr');
  for (const style of characterStyleChain(directRPr, context)) {
    applyRunProperties(properties, child(style.element, W, 'rPr'), context.theme);
  }
  applyRunProperties(properties, directRPr, context.theme);
  return properties;
}

function applyRunProperties(
  target: RunProperties,
  rPr: Element | undefined,
  theme: OfficeTheme | undefined,
): void {
  if (!rPr) {
    return;
  }

  const rFonts = child(rPr, W, 'rFonts');
  if (rFonts) {
    applyFontSlot(target, rFonts, 'ascii', 'ascii', 'asciiTheme');
    applyFontSlot(target, rFonts, 'hAnsi', 'hAnsi', 'hAnsiTheme');
    applyFontSlot(target, rFonts, 'eastAsia', 'eastAsia', 'eastAsiaTheme');
    applyFontSlot(
      target,
      rFonts,
      'complex',
      'cs',
      wordAttr(rFonts, 'cstheme') !== undefined ? 'cstheme' : 'csTheme',
    );
  }

  const size = child(rPr, W, 'sz');
  if (size) {
    const sizeValue = wordAttr(size, 'val');
    if (sizeValue) {
      target.size = normalizeNumber(sizeValue);
    }
  }

  const bold = child(rPr, W, 'b');
  if (bold) {
    target.bold = wordBoolean(bold);
  }
  const italic = child(rPr, W, 'i');
  if (italic) {
    target.italic = wordBoolean(italic);
  }
  const underline = child(rPr, W, 'u');
  if (underline) {
    const value = wordAttr(underline, 'val');
    target.underline =
      value === undefined
        ? 'single'
        : value === 'none' || value === '0' || value === 'false'
          ? ''
          : value;
  }
  const strike = child(rPr, W, 'strike');
  if (strike) {
    target.strike = wordBoolean(strike);
  }
  const caps = child(rPr, W, 'caps');
  if (caps) {
    target.caps = wordBoolean(caps);
  }
  const smallCaps = child(rPr, W, 'smallCaps');
  if (smallCaps) {
    target.smallCaps = wordBoolean(smallCaps);
  }

  const color = child(rPr, W, 'color');
  if (color) {
    target.color = resolveWordColor(color, theme, '000000');
  }
  const highlight = child(rPr, W, 'highlight');
  if (highlight) {
    const value = wordAttr(highlight, 'val');
    target.highlight =
      !value || value.toLowerCase() === 'none'
        ? null
        : HIGHLIGHT_COLORS[value] ?? `highlight:${value}`;
  }
  const shading = child(rPr, W, 'shd');
  if (shading) {
    target.shading = resolveWordShading(shading, theme);
  }
}

function applyFontSlot(
  target: RunProperties,
  rFonts: Element,
  targetKey: 'ascii' | 'hAnsi' | 'eastAsia' | 'complex',
  directName: string,
  themeName: string,
): void {
  const direct = wordAttr(rFonts, directName);
  const themeValue = wordAttr(rFonts, themeName);
  if (direct !== undefined) {
    target[targetKey] = { direct: normalizeFontName(direct) };
  } else if (themeValue !== undefined) {
    target[targetKey] = { theme: themeValue };
  }
}

function wordBoolean(element: Element): boolean {
  const value = wordAttr(element, 'val');
  return value !== '0' && value !== 'false' && value !== 'off';
}

function resolveWordColor(
  colorElement: Element,
  theme: OfficeTheme | undefined,
  fallback: string,
): string {
  const themeName = wordAttr(colorElement, 'themeColor');
  const tint = wordAttr(colorElement, 'themeTint');
  const shade = wordAttr(colorElement, 'themeShade');
  if (themeName) {
    const resolved = resolveWordThemeColor(themeName, tint, shade, theme);
    return resolved ?? `theme:${themeName}:${tint ?? ''}:${shade ?? ''}`;
  }
  const value = wordAttr(colorElement, 'val');
  if (!value || value.toLowerCase() === 'auto') {
    return fallback;
  }
  return normalizeHexColor(value) ?? value.toUpperCase();
}

function resolveWordThemeColor(
  name: string,
  tint: string | undefined,
  shade: string | undefined,
  theme: OfficeTheme | undefined,
): string | undefined {
  const key = wordThemeColorKey(name);
  const base = key ? theme?.colors.get(key) : undefined;
  if (!base) {
    return undefined;
  }
  const adjustment =
    (tint ? parseWordThemeAdjustment(tint) : 0) -
    (shade ? parseWordThemeAdjustment(shade) : 0);
  return applyColorTint(base, adjustment);
}

function parseWordThemeAdjustment(value: string): number {
  const parsed = Number.parseInt(value, 16);
  return Number.isFinite(parsed) ? Math.max(0, Math.min(255, parsed)) / 255 : 0;
}

function resolveWordShading(
  shading: Element,
  theme: OfficeTheme | undefined,
): string | null {
  const pattern = wordAttr(shading, 'val')?.toLowerCase();
  const fillText = wordAttr(shading, 'fill');
  const themeFill = wordAttr(shading, 'themeFill');
  const themeFillTint = wordAttr(shading, 'themeFillTint');
  const themeFillShade = wordAttr(shading, 'themeFillShade');

  let fill: string | undefined;
  if (themeFill) {
    fill =
      resolveWordThemeColor(themeFill, themeFillTint, themeFillShade, theme) ??
      `theme:${themeFill}:${themeFillTint ?? ''}:${themeFillShade ?? ''}`;
  } else if (fillText && fillText.toLowerCase() !== 'auto') {
    fill = normalizeHexColor(fillText) ?? fillText.toUpperCase();
  }

  if (!pattern || pattern === 'clear' || pattern === 'nil' || pattern === 'none') {
    return fill ? `fill:${fill}` : null;
  }

  const colorText = wordAttr(shading, 'color');
  const themeColor = wordAttr(shading, 'themeColor');
  const tint = wordAttr(shading, 'themeTint');
  const shade = wordAttr(shading, 'themeShade');
  const color = themeColor
    ? resolveWordThemeColor(themeColor, tint, shade, theme) ??
      `theme:${themeColor}:${tint ?? ''}:${shade ?? ''}`
    : colorText && colorText.toLowerCase() !== 'auto'
      ? normalizeHexColor(colorText) ?? colorText.toUpperCase()
      : 'auto';
  return `pattern:${pattern}:fill=${fill ?? 'none'}:color=${color}`;
}

function paragraphShading(
  paragraph: Element,
  chain: StyleDefinition[],
  context: WordStyleContext,
): string {
  let shading: string | null | undefined;
  if (context.documentDefaultsPPr) {
    const element = child(context.documentDefaultsPPr, W, 'shd');
    if (element) {
      shading = resolveWordShading(element, context.theme);
    }
  }
  for (const style of chain) {
    const pPr = child(style.element, W, 'pPr');
    const element = pPr ? child(pPr, W, 'shd') : undefined;
    if (element) {
      shading = resolveWordShading(element, context.theme);
    }
  }
  const pPr = child(paragraph, W, 'pPr');
  const direct = pPr ? child(pPr, W, 'shd') : undefined;
  if (direct) {
    shading = resolveWordShading(direct, context.theme);
  }
  return shading ?? 'none';
}

function resolveFontSlot(
  slot: FontSlot | undefined,
  theme: OfficeTheme | undefined,
  kind: 'latin' | 'eastAsia' | 'complex',
): string {
  if (slot?.direct) {
    return normalizeFontName(slot.direct) ?? '';
  }
  if (slot?.theme) {
    return (
      resolveWordThemeFont(slot.theme, theme) ??
      `theme:${slot.theme.toLowerCase()}`
    );
  }
  return (
    fallbackThemeFont(theme, kind) ??
    `theme:minor${kind === 'eastAsia' ? 'EastAsia' : kind === 'complex' ? 'Bidi' : 'HAnsi'}`
  );
}

function resolveWordThemeFont(
  reference: string,
  theme: OfficeTheme | undefined,
): string | undefined {
  if (!theme) {
    return undefined;
  }
  const lower = reference.toLowerCase();
  const scheme = lower.startsWith('major')
    ? 'major'
    : lower.startsWith('minor')
      ? 'minor'
      : undefined;
  if (!scheme) {
    return undefined;
  }
  const kind: 'latin' | 'eastAsia' | 'complex' = lower.includes('eastasia')
    ? 'eastAsia'
    : lower.includes('bidi')
      ? 'complex'
      : 'latin';
  return (
    themeTypeface(theme, scheme, kind) ??
    fallbackThemeFont(theme, kind, scheme)
  );
}

function fallbackThemeFont(
  theme: OfficeTheme | undefined,
  kind: 'latin' | 'eastAsia' | 'complex',
  scheme: 'major' | 'minor' = 'minor',
): string | undefined {
  if (!theme) {
    return undefined;
  }
  const direct = themeTypeface(theme, scheme, kind);
  if (direct) {
    return direct;
  }
  const scripts = theme[scheme].scripts;
  if (kind === 'eastAsia') {
    for (const script of ['Hans', 'Hant', 'Jpan', 'Hang']) {
      const font = scripts.get(script);
      if (font) {
        return font;
      }
    }
  }
  if (kind === 'complex') {
    for (const script of ['Arab', 'Hebr', 'Thai']) {
      const font = scripts.get(script);
      if (font) {
        return font;
      }
    }
  }
  return undefined;
}

function runStyleKey(properties: RunProperties, context: WordStyleContext): string {
  const fonts = [
    resolveFontSlot(properties.ascii, context.theme, 'latin'),
    resolveFontSlot(properties.hAnsi, context.theme, 'latin'),
    resolveFontSlot(properties.eastAsia, context.theme, 'eastAsia'),
    resolveFontSlot(properties.complex, context.theme, 'complex'),
  ].join(',');

  return JSON.stringify([
    fonts,
    normalizeNumber(properties.size ?? '22'),
    properties.bold ?? false,
    properties.italic ?? false,
    properties.underline ?? '',
    properties.strike ?? false,
    properties.caps ?? false,
    properties.smallCaps ?? false,
    properties.color ?? '000000',
    properties.highlight ?? 'none',
    properties.shading ?? 'none',
  ]);
}

function normalizeNumber(value: string): string {
  const number = Number(value);
  return Number.isFinite(number) ? String(number) : value.trim();
}

function paragraphStyleSignature(
  paragraph: Element,
  context: WordStyleContext,
  chain?: StyleDefinition[],
): string {
  const styles = chain ?? paragraphStyleChain(paragraph, context);
  const shading = paragraphShading(paragraph, styles, context);
  const segments = collectRunSegments(paragraph, styles, context);
  return `p:${shading}\n${segments
    .map((segment) => `${segment.length}@${segment.style}`)
    .join('\n')}`;
}

function collectRunSegments(
  paragraph: Element,
  chain: StyleDefinition[],
  context: WordStyleContext,
): RunSegment[] {
  const segments: RunSegment[] = [];
  const addRun = (run: Element): void => {
    const text = visibleRunText(run);
    const length = Array.from(text).filter((char) => !/\s/.test(char)).length;
    if (length === 0) {
      return;
    }
    const style = runStyleKey(resolveRunProperties(run, chain, context), context);
    const previous = segments[segments.length - 1];
    if (previous && previous.style === style) {
      previous.length += length;
    } else {
      segments.push({ style, length });
    }
  };

  const visit = (parent: Element): void => {
    for (const element of childElements(parent)) {
      const tag = localName(element);
      if (
        tag === 'pPr' ||
        tag === 'rPr' ||
        tag === 'del' ||
        tag === 'moveFrom' ||
        tag === 'p' ||
        tag === 'tbl'
      ) {
        continue;
      }
      if (tag === 'r') {
        addRun(element);
      } else {
        visit(element);
      }
    }
  };
  visit(paragraph);
  return segments;
}

function visibleRunText(run: Element): string {
  let result = '';
  const visit = (parent: Element): void => {
    for (const element of childElements(parent)) {
      const tag = localName(element);
      if (
        tag === 'rPr' ||
        tag === 'del' ||
        tag === 'moveFrom' ||
        tag === 'drawing' ||
        tag === 'pict' ||
        tag === 'object' ||
        tag === 'p' ||
        tag === 'tbl'
      ) {
        continue;
      }
      if (tag === 't') {
        result += element.textContent ?? '';
      } else {
        visit(element);
      }
    }
  };
  visit(run);
  return result;
}

function tableStyleSignature(table: Element, context: WordStyleContext): string {
  const tblPr = child(table, W, 'tblPr');
  const styleElement = tblPr ? child(tblPr, W, 'tblStyle') : undefined;
  const styleId = styleElement ? wordAttr(styleElement, 'val') : undefined;
  const styleFingerprint = tableStyleFingerprint(styleId, context);
  const lookElement = tblPr ? child(tblPr, W, 'tblLook') : undefined;
  const look = lookElement ? attributeSignature(lookElement) : '';
  const tableShading = tblPr
    ? shadingFromPropertyElement(tblPr, context.theme)
    : 'none';

  const rows = childElements(table).filter((element) => localName(element) === 'tr');
  const rowSignatures = rows.map((row) => tableRowSignature(row, context));
  return `tbl(${styleFingerprint};look=${look};shade=${tableShading})[${rowSignatures.join('/')}]`;
}

function tableStyleFingerprint(
  styleId: string | undefined,
  context: WordStyleContext,
): string {
  if (!styleId) {
    return '';
  }
  const chain = styleChain(context, styleId);
  if (chain.length === 0) {
    return styleId;
  }
  const source = chain
    .map((style) => {
      const parts = [tableStyleRelevantProperties(style.element, context)];
      for (const element of childElements(style.element)) {
        if (localName(element) !== 'tblStylePr') {
          continue;
        }
        parts.push(
          `condition:${wordAttr(element, 'type') ?? ''}:${tableStyleRelevantProperties(
            element,
            context,
          )}`,
        );
      }
      return parts.join('|');
    })
    .join('\n');
  return `${styleId}:${createHash('sha1').update(source).digest('hex')}`;
}

function tableStyleRelevantProperties(
  container: Element,
  context: WordStyleContext,
): string {
  const rPr = child(container, W, 'rPr');
  let run = '';
  if (rPr) {
    const properties: RunProperties = {};
    applyRunProperties(properties, rPr, context.theme);
    run = runStyleKey(properties, context);
  }
  const pPr = child(container, W, 'pPr');
  const tblPr = child(container, W, 'tblPr');
  const trPr = child(container, W, 'trPr');
  const tcPr = child(container, W, 'tcPr');
  return JSON.stringify([
    run,
    pPr ? shadingFromPropertyElement(pPr, context.theme) : 'none',
    tblPr ? shadingFromPropertyElement(tblPr, context.theme) : 'none',
    tblPr ? wordAttr(tblPr, 'tblStyleRowBandSize') ?? '' : '',
    tblPr ? wordAttr(tblPr, 'tblStyleColBandSize') ?? '' : '',
    trPr ? shadingFromPropertyElement(trPr, context.theme) : 'none',
    tcPr ? shadingFromPropertyElement(tcPr, context.theme) : 'none',
  ]);
}

function tableRowSignature(row: Element, context: WordStyleContext): string {
  const trPr = child(row, W, 'trPr');
  const rowShading = trPr ? shadingFromPropertyElement(trPr, context.theme) : 'none';
  const header = trPr ? Boolean(child(trPr, W, 'tblHeader')) : false;
  const cells = childElements(row).filter((element) => localName(element) === 'tc');
  const cellSignatures = cells.map((cell) => tableCellSignature(cell, context));
  return `r(h=${header ? 1 : 0};shade=${rowShading})[${cellSignatures.join('|')}]`;
}

function tableCellSignature(cell: Element, context: WordStyleContext): string {
  const tcPr = child(cell, W, 'tcPr');
  const shading = tcPr ? shadingFromPropertyElement(tcPr, context.theme) : 'none';
  const contents: string[] = [];
  for (const element of childElements(cell)) {
    const tag = localName(element);
    if (tag === 'p') {
      contents.push(paragraphStyleSignature(element, context));
    } else if (tag === 'tbl') {
      contents.push(tableStyleSignature(element, context));
    }
  }
  return `c(shade=${shading})[${contents.join(';')}]`;
}

function shadingFromPropertyElement(
  container: Element,
  theme: OfficeTheme | undefined,
): string {
  const shading = child(container, W, 'shd');
  return (shading ? resolveWordShading(shading, theme) : null) ?? 'none';
}

function attributeSignature(element: Element): string {
  const attributes: string[] = [];
  for (let index = 0; index < element.attributes.length; index += 1) {
    const attribute = element.attributes.item(index);
    if (attribute) {
      attributes.push(`${attribute.name}=${attribute.value}`);
    }
  }
  attributes.sort();
  return attributes.join(';');
}
