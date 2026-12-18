import sanitizeHtml from 'sanitize-html';

const NAMED_ENTITIES: Record<string, string> = {
  nbsp: ' ',
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  rsquo: '’',
  lsquo: '‘',
  rdquo: '”',
  ldquo: '“',
  ndash: '–',
  mdash: '—',
  hellip: '…',
  bull: '•',
  middot: '·',
  euro: '€',
  copy: '©',
  reg: '®',
  trade: '™',
  times: '×',
  ccedil: 'ç',
  Ccedil: 'Ç',
  uuml: 'ü',
  Uuml: 'Ü',
  ouml: 'ö',
  Ouml: 'Ö',
  aacute: 'á',
  eacute: 'é',
  iacute: 'í',
  oacute: 'ó',
  uacute: 'ú',
  zwnj: '',
  zwj: '',
  shy: '',
  lrm: '',
  rlm: '',
};

export function decodeHtmlEntities(input: string): string {
  if (!input) return '';
  return input
    .replace(/&#(\d+);/g, (_m, dec) => {
      const code = Number(dec);
      if (!Number.isFinite(code) || code <= 0 || code > 0x10ffff) return '';
      if (code === 847 || code === 8203 || code === 8204 || code === 8205 || code === 65279 || code === 173) {
        return '';
      }
      if (code === 160) return ' ';
      try {
        return String.fromCodePoint(code);
      } catch {
        return '';
      }
    })
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => {
      const code = Number.parseInt(hex, 16);
      if (!Number.isFinite(code) || code <= 0 || code > 0x10ffff) return '';
      if (code === 0x034f || code === 0x200b || code === 0x200c || code === 0x200d || code === 0xfeff || code === 0x00ad) {
        return '';
      }
      if (code === 0x00a0) return ' ';
      try {
        return String.fromCodePoint(code);
      } catch {
        return '';
      }
    })
    .replace(/&([a-zA-Z]+);/g, (full, name) => {
      if (Object.prototype.hasOwnProperty.call(NAMED_ENTITIES, name)) {
        return NAMED_ENTITIES[name];
      }
      return full;
    });
}

export function stripInvisibleEmailArtifacts(text: string): string {
  if (!text) return '';
  return text
    .replace(/[\u034F\u200B-\u200F\u202A-\u202E\u2060\uFEFF\u00AD\u180E\u2800\u3164\uFFA0]/g, '')
    .replace(/\u00A0/g, ' ');
}

export function cleanPlainEmailText(rawText: string): string {
  if (!rawText) return '';
  let text = stripInvisibleEmailArtifacts(decodeHtmlEntities(rawText));

  text = text
    // Remove leftover HTML comments, MSO/CSS rule blocks if leaked into plain text
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/@media[^{]*\{(?:[^{}]*|\{[^{}]*\})*\}/gi, ' ')
    .replace(/@font-face\s*\{[^}]*\}/gi, ' ')
    .replace(/(?:^|\n)[ \t]*[.#*@a-zA-Z0-9_:,>\s[\]="'()-]{1,120}\{[^{}]*?:[^{}]*?\}[ \t]*/g, '\n')
    // Remove bracketed URLs and [image: ...] placeholders commonly generated in marketing plain text
    .replace(/<\s*https?:\/\/[^>\s]+\s*>/gi, '')
    .replace(/\(\s*https?:\/\/[^)\s]{35,}\s*\)/gi, '')
    .replace(/\[\s*https?:\/\/[^\]\s]+\s*\]/gi, '')
    .replace(/\[(?:image|cid|resim|logo)[^\]]*\]/gi, '')
    // Remove gigantic tracking/redirect URLs (keep short human-readable links)
    .replace(/https?:\/\/[^\s]{60,}/gi, '')
    // Remove lines made solely of punctuation/dividers
    .replace(/^[ \t]*[*=\-_~|•·.+]{3,}[ \t]*$/gm, '')
    // Remove empty parentheses left after stripping URLs
    .replace(/\(\s*\)/g, '')
    .replace(/\[\s*\]/g, '');

  return text
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n[ \t]+/g, '\n')
    .replace(/[ \t]{2,}/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function stripHtmlToCleanText(html: string): string {
  if (!html) return '';
  const withoutBlocks = html
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<xml[\s\S]*?<\/xml>/gi, ' ')
    .replace(/<o:OfficeDocumentSettings[\s\S]*?<\/o:OfficeDocumentSettings>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<noscript[\s\S]*?<\/noscript>/gi, ' ')
    .replace(/<head[\s\S]*?<\/head>/gi, ' ')
    .replace(/<title[\s\S]*?<\/title>/gi, ' ')
    // Skip hidden preheader elements commonly used in newsletters (e.g. display:none; max-height:0)
    .replace(
      /<(?:div|span|p)[^>]*style\s*=\s*["'][^"']*(?:display\s*:\s*none|max-height\s*:\s*0(?:px)?|font-size\s*:\s*[01]px|opacity\s*:\s*0(?:\.0+)?)[^"']*["'][^>]*>[\s\S]*?<\/(?:div|span|p)>/gi,
      ' '
    )
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|tr|h[1-6]|section|article|table|blockquote)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ');

  return cleanPlainEmailText(withoutBlocks);
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function plainTextToEmailHtml(plainText: string): string {
  const cleaned = stripInvisibleEmailArtifacts(decodeHtmlEntities(plainText || '')).trim();
  if (!cleaned) {
    return wrapHtmlDocument('<p style="color:#5B5B5B;">(Bu iletide görüntülenecek içerik bulunamadı.)</p>');
  }

  const escaped = escapeHtml(cleaned);
  const linked = escaped.replace(
    /(https?:\/\/[^\s<]+)/g,
    '<a href="$1" target="_blank" rel="noopener noreferrer">$1</a>'
  );
  const htmlBody = `<div style="white-space:pre-wrap;font-size:14px;line-height:1.6;color:#222222;">${linked}</div>`;
  return wrapHtmlDocument(htmlBody);
}

function wrapHtmlDocument(innerHtml: string): string {
  return `<!doctype html>
<html lang="tr">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<base target="_blank" />
<style>
  html, body {
    margin: 0;
    padding: 0;
    background-color: #ffffff;
    color: #222222;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
    line-height: 1.5;
    -webkit-text-size-adjust: 100%;
  }
  .mail-root {
    padding: 16px;
    max-width: 100%;
    overflow-x: auto;
    word-wrap: break-word;
    overflow-wrap: anywhere;
  }
  img {
    max-width: 100%;
    height: auto;
  }
  table {
    max-width: 100% !important;
  }
  a {
    color: #296D20;
  }
</style>
</head>
<body>
  <div class="mail-root">${innerHtml}</div>
</body>
</html>`;
}

function isSafeImageSrc(src: string): boolean {
  const trimmed = src.trim();
  if (!trimmed) return false;
  if (/^https?:\/\//i.test(trimmed)) return true;
  if (/^data:image\/(png|jpeg|jpg|gif|webp);base64,[A-Za-z0-9+/=]+$/i.test(trimmed)) {
    return true;
  }
  return false;
}

export function sanitizeEmailHtmlDocument(
  rawHtml: string,
  plainFallbackText: string,
  cidMap?: Map<string, string>
): string {
  if (!rawHtml || !rawHtml.trim()) {
    return plainTextToEmailHtml(plainFallbackText);
  }

  let prepared = rawHtml
    .replace(/<!--\[if[\s\S]*?<!\[endif\]-->/gi, '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<xml[\s\S]*?<\/xml>/gi, '')
    .replace(/<o:OfficeDocumentSettings[\s\S]*?<\/o:OfficeDocumentSettings>/gi, '');

  if (cidMap && cidMap.size > 0) {
    prepared = prepared.replace(/cid:([^"'\s>)]+)/gi, (full, cidRaw: string) => {
      const key = cidRaw.replace(/^<|>$/g, '').trim().toLowerCase();
      return cidMap.get(key) || full;
    });
  }

  const sanitizedBody = sanitizeHtml(prepared, {
    allowedTags: [
      'div',
      'span',
      'p',
      'br',
      'hr',
      'h1',
      'h2',
      'h3',
      'h4',
      'h5',
      'h6',
      'strong',
      'b',
      'em',
      'i',
      'u',
      's',
      'strike',
      'small',
      'sub',
      'sup',
      'blockquote',
      'pre',
      'code',
      'ul',
      'ol',
      'li',
      'table',
      'thead',
      'tbody',
      'tfoot',
      'tr',
      'th',
      'td',
      'caption',
      'colgroup',
      'col',
      'img',
      'a',
      'center',
      'font',
      'figure',
      'figcaption',
      'article',
      'section',
      'header',
      'footer',
    ],
    disallowedTagsMode: 'discard',
    allowedAttributes: {
      '*': ['style', 'align', 'valign', 'bgcolor', 'width', 'height', 'dir', 'lang'],
      a: ['href', 'title', 'target', 'rel', 'style'],
      img: ['src', 'alt', 'title', 'width', 'height', 'border', 'align', 'style'],
      table: ['border', 'cellpadding', 'cellspacing', 'width', 'align', 'bgcolor', 'style'],
      td: ['colspan', 'rowspan', 'align', 'valign', 'bgcolor', 'width', 'height', 'style'],
      th: ['colspan', 'rowspan', 'align', 'valign', 'bgcolor', 'width', 'height', 'style'],
      font: ['color', 'face', 'size', 'style'],
    },
    allowedSchemes: ['http', 'https', 'mailto', 'tel'],
    allowedSchemesByTag: {
      img: ['http', 'https', 'data'],
    },
    transformTags: {
      '*': (tagName, attribs) => {
        const nextAttribs: Record<string, string> = { ...attribs };
        if (nextAttribs.style) {
          nextAttribs.style = nextAttribs.style
            .replace(/expression\s*\([^)]*\)/gi, '')
            .replace(/javascript:/gi, '')
            .replace(/vbscript:/gi, '');
        }
        return { tagName, attribs: nextAttribs };
      },
      a: (tagName, attribs) => {
        const href = (attribs.href || '').trim();
        const isSafeHref =
          /^(https?:\/\/|mailto:|tel:|#)/i.test(href) && !/javascript:|vbscript:|data:/i.test(href);
        if (!isSafeHref) {
          const safeAttribs: Record<string, string> = {};
          if (attribs.style) {
            safeAttribs.style = attribs.style;
          }
          return {
            tagName: 'span',
            attribs: safeAttribs,
          };
        }
        return {
          tagName,
          attribs: {
            ...attribs,
            href,
            target: '_blank',
            rel: 'noopener noreferrer',
          },
        };
      },
      img: (tagName, attribs) => {
        const src = (attribs.src || '').trim();
        if (!isSafeImageSrc(src)) {
          return {
            tagName: 'span',
            attribs: {} as Record<string, string>,
          };
        }
        return {
          tagName,
          attribs: {
            ...attribs,
            src,
          },
        };
      },
    },
  });

  if (!sanitizedBody || !sanitizedBody.trim()) {
    return plainTextToEmailHtml(plainFallbackText);
  }

  return wrapHtmlDocument(sanitizedBody);
}
