import { createHash } from 'crypto';
import { HTMLElement, Node, NodeType, parse } from 'node-html-parser';

const CONTAINER_TAGS = new Set([
  'div',
  'section',
  'article',
  'main',
  'header',
  'footer',
  'body',
  'figure',
]);

const BLOCK_TAGS = new Set([
  'p',
  'div',
  'section',
  'article',
  'main',
  'header',
  'footer',
  'blockquote',
  'pre',
  'ul',
  'ol',
  'li',
  'table',
  'thead',
  'tbody',
  'tfoot',
  'tr',
  'td',
  'th',
  'h1',
  'h2',
  'h3',
  'h4',
  'h5',
  'h6',
  'figure',
  'figcaption',
  'hr',
]);

/**
 * Flattens the semantic HTML produced by mammoth into readable lines for
 * diffing. Headings, lists and table rows keep their structure; text-only
 * formatting (bold, colour, font) is intentionally not represented.
 */
export function wordHtmlToText(html: string): string {
  if (!html || !html.trim()) {
    return '';
  }

  const root = parse(html);
  const lines: string[] = [];
  renderBlocks(root, lines);
  return lines.join('\n');
}

function renderBlocks(parent: ParentLike, lines: string[]): void {
  for (const child of parent.childNodes) {
    if (child.nodeType === NodeType.TEXT_NODE) {
      const text = normalizeWhitespace(child.textContent);
      if (text) {
        lines.push(text);
      }
      continue;
    }
    if (child.nodeType === NodeType.ELEMENT_NODE) {
      renderBlock(child as HTMLElement, lines);
    }
  }
}

function renderBlock(element: HTMLElement, lines: string[]): void {
  const tag = element.tagName.toLowerCase();

  if (/^h[1-6]$/.test(tag)) {
    const text = normalizeWhitespace(inlineText(element));
    if (text) {
      lines.push(`${'#'.repeat(Number(tag[1]))} ${text}`);
    }
    return;
  }

  switch (tag) {
    case 'p': {
      const text = normalizeWhitespace(inlineText(element));
      if (text) {
        lines.push(text);
      }
      return;
    }
    case 'ul':
    case 'ol':
      renderList(element, lines, 0, tag === 'ol');
      return;
    case 'table':
      renderTable(element, lines);
      return;
    case 'blockquote': {
      const inner: string[] = [];
      renderBlocks(element, inner);
      for (const line of inner) {
        lines.push(`> ${line}`);
      }
      return;
    }
    case 'pre': {
      const raw = element.textContent.replace(/\r\n?/g, '\n');
      for (const line of raw.split('\n')) {
        if (line.trim()) {
          lines.push(`    ${line}`);
        }
      }
      return;
    }
    case 'hr':
      lines.push('---');
      return;
    case 'img':
      lines.push(imageToken(element));
      return;
    case 'br':
      return;
    default:
      break;
  }

  if (CONTAINER_TAGS.has(tag)) {
    renderBlocks(element, lines);
    return;
  }

  const hasBlockChildren = element.childNodes.some(
    (child) =>
      child.nodeType === NodeType.ELEMENT_NODE &&
      BLOCK_TAGS.has((child as HTMLElement).tagName.toLowerCase()),
  );
  if (hasBlockChildren) {
    renderBlocks(element, lines);
    return;
  }

  const text = normalizeWhitespace(inlineText(element));
  if (text) {
    lines.push(text);
  }
}

function renderList(
  list: HTMLElement,
  lines: string[],
  depth: number,
  ordered: boolean,
): void {
  let index = 0;
  for (const child of list.childNodes) {
    if (
      child.nodeType !== NodeType.ELEMENT_NODE ||
      (child as HTMLElement).tagName.toLowerCase() !== 'li'
    ) {
      continue;
    }

    const item = child as HTMLElement;
    index += 1;
    const nestedLists: HTMLElement[] = [];
    let text = '';

    for (const itemChild of item.childNodes) {
      if (itemChild.nodeType === NodeType.ELEMENT_NODE) {
        const itemChildElement = itemChild as HTMLElement;
        const itemChildTag = itemChildElement.tagName.toLowerCase();
        if (itemChildTag === 'ul' || itemChildTag === 'ol') {
          nestedLists.push(itemChildElement);
          continue;
        }
      }
      text += inlineText(itemChild);
    }

    const cleanText = normalizeWhitespace(text);
    if (cleanText) {
      const indent = '  '.repeat(depth);
      lines.push(`${indent}${ordered ? `${index}. ` : '- '}${cleanText}`);
    }

    for (const nested of nestedLists) {
      renderList(nested, lines, depth + 1, nested.tagName.toLowerCase() === 'ol');
    }
  }
}

function renderTable(table: HTMLElement, lines: string[]): void {
  const rows: HTMLElement[] = [];

  const collectRows = (container: HTMLElement): void => {
    for (const child of container.childNodes) {
      if (child.nodeType !== NodeType.ELEMENT_NODE) {
        continue;
      }
      const element = child as HTMLElement;
      const tag = element.tagName.toLowerCase();
      if (tag === 'tr') {
        rows.push(element);
      } else if (tag === 'thead' || tag === 'tbody' || tag === 'tfoot') {
        collectRows(element);
      }
    }
  };

  collectRows(table);

  for (const row of rows) {
    const cells: string[] = [];
    for (const child of row.childNodes) {
      if (child.nodeType !== NodeType.ELEMENT_NODE) {
        continue;
      }
      const cell = child as HTMLElement;
      const tag = cell.tagName.toLowerCase();
      if (tag === 'td' || tag === 'th') {
        cells.push(normalizeWhitespace(inlineText(cell)));
      }
    }

    if (cells.length === 0 || cells.every((cell) => !cell)) {
      continue;
    }
    lines.push(`| ${cells.join(' | ')} |`);
  }
}

function inlineText(node: Node): string {
  if (node.nodeType === NodeType.TEXT_NODE) {
    return node.textContent;
  }
  if (node.nodeType !== NodeType.ELEMENT_NODE) {
    return '';
  }

  const element = node as HTMLElement;
  const tag = element.tagName.toLowerCase();

  if (tag === 'br') {
    return ' ';
  }
  if (tag === 'img') {
    return ` ${imageToken(element)} `;
  }
  if (tag === 'a') {
    const text = inlineChildren(element);
    const href = element.getAttribute('href');
    if (!href || href.startsWith('#') || href.trim() === text.trim()) {
      return text;
    }
    return text ? `${text} <${href}>` : `<${href}>`;
  }

  const inner = inlineChildren(element);
  return BLOCK_TAGS.has(tag) ? ` ${inner} ` : inner;
}

function inlineChildren(element: HTMLElement): string {
  return element.childNodes.map(inlineText).join('');
}

function imageToken(image: HTMLElement): string {
  const src = image.getAttribute('src') ?? '';
  const marker = /^office-image:sha1:([0-9a-f]+)$/i.exec(src);
  let hash = marker ? marker[1].toLowerCase() : '';

  if (!hash && src) {
    hash = createHash('sha1').update(src).digest('hex').slice(0, 10);
  }

  const alt = normalizeWhitespace(image.getAttribute('alt') ?? '');
  const details: string[] = [];
  if (hash) {
    details.push(`sha1:${hash}`);
  }
  if (alt) {
    details.push(`alt:${alt}`);
  }
  return `[image${details.length > 0 ? ` ${details.join(' ')}` : ''}]`;
}

function normalizeWhitespace(value: string): string {
  return value.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
}

type ParentLike = Pick<HTMLElement, 'childNodes'>;
