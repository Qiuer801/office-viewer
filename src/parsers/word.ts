import { createHash } from 'crypto';
import mammoth from 'mammoth';
import WordExtractor from 'word-extractor';

export interface WordParseResult {
  html: string;
  notices: string[];
}

/**
 * Mammoth understands the built-in English style names. These extra mappings
 * cover common localized style names that appear in Chinese Word documents.
 */
const WORD_STYLE_MAP = [
  "p[style-name='Title'] => h1.docx-title:fresh",
  "p[style-name='Subtitle'] => p.docx-subtitle:fresh",
  "p[style-name='Quote'] => blockquote:fresh",
  "p[style-name='Intense Quote'] => blockquote:fresh",
  "p[style-name='标题'] => h1.docx-title:fresh",
  "p[style-name='副标题'] => p.docx-subtitle:fresh",
  "p[style-name='标题 1'] => h1:fresh",
  "p[style-name='标题 2'] => h2:fresh",
  "p[style-name='标题 3'] => h3:fresh",
  "p[style-name='标题 4'] => h4:fresh",
  "p[style-name='标题 5'] => h5:fresh",
  "p[style-name='标题 6'] => h6:fresh",
  "p[style-name='引用'] => blockquote:fresh",
];

/**
 * Converts a .docx buffer to semantic HTML. Images are embedded as data URIs
 * by mammoth, so the resulting HTML is fully self-contained.
 */
export async function parseDocx(buffer: Buffer): Promise<WordParseResult> {
  const result = await mammoth.convertToHtml(
    { buffer },
    {
      styleMap: WORD_STYLE_MAP,
      includeDefaultStyleMap: true,
      includeEmbeddedStyleMap: true,
    },
  );

  return {
    html: result.value,
    notices: [],
  };
}

/**
 * Produces semantic HTML for Git diffing. Images are replaced by a short
 * content hash instead of a base64 data URI so image changes are detectable
 * without inflating the diff text with embedded image payloads.
 */
export async function parseDocxForDiff(buffer: Buffer): Promise<string> {
  const result = await mammoth.convertToHtml(
    { buffer },
    {
      styleMap: WORD_STYLE_MAP,
      includeDefaultStyleMap: true,
      includeEmbeddedStyleMap: true,
      convertImage: mammoth.images.imgElement(async (image) => {
        const data = await image.read();
        const hash = createHash('sha1').update(data).digest('hex').slice(0, 10);
        return { src: `office-image:sha1:${hash}` };
      }),
    },
  );

  return result.value;
}

/**
 * Legacy binary .doc files cannot be rendered faithfully without a full layout
 * engine. word-extractor reliably pulls out the text, which we show as plain
 * paragraphs with a clear notice.
 */
export async function parseLegacyDoc(buffer: Buffer, notice: string): Promise<WordParseResult> {
  const extractor = new WordExtractor();
  const document = await extractor.extract(buffer);
  const body = document.getBody().replace(/\r\n?/g, '\n').replace(/\n+$/, '');

  if (!body.trim()) {
    return { html: '', notices: [notice] };
  }

  const paragraphs = body.split('\n').map((line) => {
    if (!line.trim()) {
      return '<p class="doc-blank-line"><br></p>';
    }
    return `<p>${escapeHtml(line)}</p>`;
  });

  return {
    html: `<div class="legacy-doc">${paragraphs.join('')}</div>`,
    notices: [notice],
  };
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
