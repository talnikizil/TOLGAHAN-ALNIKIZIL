/**
 * Client-side readability cleaner & structural parser for email text
 * so Özet & Temiz Metin displays crisp editorial paragraphs, lists,
 * and separated signatures instead of flat line-by-line raw text.
 */
export function cleanReadableEmailText(raw: string): string {
  if (!raw) return '';
  return raw
    .replace(/[\u034F\u200B-\u200F\u202A-\u202E\u2060\uFEFF\u00AD\u180E\u2800\u3164\uFFA0]/g, '')
    .replace(/\u00A0/g, ' ')
    .replace(/&#847;|&zwnj;|&zwj;|&nbsp;/gi, ' ')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/@media[^{]*\{(?:[^{}]*|\{[^{}]*\})*\}/gi, ' ')
    .replace(/@font-face\s*\{[^}]*\}/gi, ' ')
    .replace(/(?:^|\n)[ \t]*[.#*@a-zA-Z0-9_:,>\s[\]="'()-]{1,120}\{[^{}]*?:[^{}]*?\}[ \t]*/g, '\n')
    .replace(/<\s*https?:\/\/[^>\s]+\s*>/gi, '')
    .replace(/\(\s*https?:\/\/[^)\s]{35,}\s*\)/gi, '')
    .replace(/\[\s*https?:\/\/[^\]\s]+\s*\]/gi, '')
    .replace(/\[(?:image|cid|resim|logo)[^\]]*\]/gi, '')
    .replace(/https?:\/\/[^\s]{60,}/gi, '')
    .replace(/^[ \t]*[*=\-_~|•·.+]{3,}[ \t]*$/gm, '')
    .replace(/\(\s*\)/g, '')
    .replace(/\[\s*\]/g, '')
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n[ \t]+/g, '\n')
    .replace(/[ \t]{2,}/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export type EmailTextBlock =
  | { type: 'heading'; text: string }
  | { type: 'paragraph'; text: string }
  | { type: 'list'; items: string[] }
  | { type: 'signature'; lines: string[] };

const SIGNATURE_TRIGGER_RE =
  /^(saygılarımla|saygılar|iyi çalışmalar|iyi günler|teşekkürler|sevgilerimle|best regards|kind regards|regards|sincerely|cheers|sent from my|outlook for|iphone|kimden:|from:|gönderen:|on .+ wrote:)/i;

const BULLET_LINE_RE = /^(?:[-•*▪◦‣]|\d+[.)])\s+(.+)$/;

export function parseReadableEmailBlocks(raw: string): EmailTextBlock[] {
  const cleaned = cleanReadableEmailText(raw);
  if (!cleaned) return [];

  const rawLines = cleaned.split('\n').map((l) => l.trim());
  const blocks: EmailTextBlock[] = [];

  let paragraphBuffer: string[] = [];
  let listBuffer: string[] = [];
  let signatureBuffer: string[] = [];
  let inSignature = false;

  const flushParagraph = () => {
    if (paragraphBuffer.length === 0) return;
    const joined = paragraphBuffer.join(' ').replace(/\s{2,}/g, ' ').trim();
    if (joined) {
      // Short standalone uppercase/title-like lines act as clean subheadings
      if (
        joined.length <= 68 &&
        !/[.!?]$/.test(joined) &&
        paragraphBuffer.length === 1 &&
        joined.split(/\s+/).length <= 8
      ) {
        blocks.push({ type: 'heading', text: joined });
      } else {
        blocks.push({ type: 'paragraph', text: joined });
      }
    }
    paragraphBuffer = [];
  };

  const flushList = () => {
    if (listBuffer.length === 0) return;
    blocks.push({ type: 'list', items: [...listBuffer] });
    listBuffer = [];
  };

  for (let i = 0; i < rawLines.length; i++) {
    const line = rawLines[i];

    if (!line) {
      if (!inSignature) {
        flushParagraph();
        flushList();
      }
      continue;
    }

    if (inSignature) {
      signatureBuffer.push(line);
      continue;
    }

    if (SIGNATURE_TRIGGER_RE.test(line)) {
      flushParagraph();
      flushList();
      inSignature = true;
      signatureBuffer.push(line);
      continue;
    }

    const bulletMatch = line.match(BULLET_LINE_RE);
    if (bulletMatch) {
      flushParagraph();
      listBuffer.push(bulletMatch[1].trim());
      continue;
    }

    flushList();

    // If previous buffered line ended cleanly with sentence punctuation and this looks like a new sentence/topic, start a fresh paragraph
    if (
      paragraphBuffer.length > 0 &&
      /[.!?…:]$/.test(paragraphBuffer[paragraphBuffer.length - 1]) &&
      line.length > 36
    ) {
      flushParagraph();
    }

    paragraphBuffer.push(line);

    // Keep paragraphs readable (~380 chars max before breaking naturally)
    const currentLen = paragraphBuffer.reduce((sum, item) => sum + item.length, 0);
    if (currentLen > 380 && /[.!?…]$/.test(line)) {
      flushParagraph();
    }
  }

  flushParagraph();
  flushList();

  if (signatureBuffer.length > 0) {
    blocks.push({ type: 'signature', lines: signatureBuffer.slice(0, 12) });
  }

  return blocks;
}
