import DOMPurify from 'dompurify';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import type { OutlineItem, ParsedDoc } from '../types';

/**
 * Validates that an ArrayBuffer is a real .docx OOXML ZIP archive
 * containing word/document.xml before attempting to parse or render it.
 */
export async function validateDocxBuffer(
  buffer: ArrayBuffer,
  fileName: string
): Promise<void> {
  if (!buffer || buffer.byteLength === 0) {
    throw new Error("Tanlangan fayl bo'sh. Iltimos, boshqa Word faylini tanlang.");
  }

  const lower = fileName.toLowerCase();
  if (lower.endsWith('.doc') && !lower.endsWith('.docx')) {
    throw new Error(
      "Eski .doc formati qo'llab-quvvatlanmaydi. Hujjatni zamonaviy .docx formatida saqlab qayta ochib ko'ring."
    );
  }

  // Check ZIP magic bytes (PK\x03\x04)
  const header = new Uint8Array(buffer.slice(0, 4));
  const isZip = header[0] === 0x50 && header[1] === 0x4b;
  if (!isZip) {
    throw new Error(
      "Bu fayl haqiqiy Word (.docx) hujjati emas yoki shikastlangan ko'rinadi."
    );
  }

  try {
    const zip = await JSZip.loadAsync(buffer);
    if (!zip.file('word/document.xml')) {
      throw new Error(
        "Fayl ichida Word hujjati topilmadi. Iltimos, to'g'ri .docx fayl yuklang."
      );
    }
  } catch (err) {
    if (err instanceof Error && err.message.includes('Fayl')) {
      throw err;
    }
    throw new Error(
      "Hujjatni ochib bo'lmadi. Fayl parol bilan himoyalangan yoki shikastlangan bo'lishi mumkin."
    );
  }
}

/**
 * Parses a .docx ArrayBuffer into clean sanitized HTML for Reflowable Reading Mode,
 * extracts headings for the clickable Table of Contents (Mundarija),
 * and computes word/character/reading-time metrics.
 */
export async function parseDocx(
  buffer: ArrayBuffer,
  fileName: string
): Promise<ParsedDoc> {
  await validateDocxBuffer(buffer, fileName);

  // Clone the ArrayBuffer because mammoth/jszip consumers may transfer or read views
  const bufferCopy = buffer.slice(0);

  const [htmlResult, rawResult] = await Promise.all([
    mammoth.convertToHtml(
      { arrayBuffer: bufferCopy },
      {
        styleMap: [
          "p[style-name='Title'] => h1:fresh",
          "p[style-name='Subtitle'] => h2:fresh",
          "p[style-name='Heading 1'] => h1:fresh",
          "p[style-name='Heading 2'] => h2:fresh",
          "p[style-name='Heading 3'] => h3:fresh",
          "p[style-name='Heading 4'] => h4:fresh",
        ],
      }
    ),
    mammoth.extractRawText({ arrayBuffer: buffer.slice(0) }),
  ]);

  const sanitizedHtml = DOMPurify.sanitize(htmlResult.value || '', {
    USE_PROFILES: { html: true },
    ADD_ATTR: ['target', 'rel'],
  });

  // Parse into a temporary DOM container to assign heading IDs & build outline
  const parser = new DOMParser();
  const doc = parser.parseFromString(sanitizedHtml, 'text/html');

  // Ensure external links open safely
  doc.querySelectorAll('a[href]').forEach((anchor) => {
    const href = anchor.getAttribute('href') || '';
    if (href.startsWith('http://') || href.startsWith('https://')) {
      anchor.setAttribute('target', '_blank');
      anchor.setAttribute('rel', 'noopener noreferrer');
    }
  });

  const outline: OutlineItem[] = [];
  const headings = doc.querySelectorAll('h1, h2, h3, h4');
  headings.forEach((heading, idx) => {
    const text = (heading.textContent || '').trim();
    if (!text) return;
    const id = `doc-heading-${idx}`;
    heading.setAttribute('id', id);
    const level = Number(heading.tagName.replace('H', '')) || 1;
    outline.push({ id, level, text });
  });

  // Fallback outline detection: if a Word document didn't use Heading styles,
  // detect short standalone bold paragraphs as section headers for convenience
  if (outline.length === 0) {
    const paragraphs = Array.from(doc.querySelectorAll('p'));
    paragraphs.forEach((p, idx) => {
      const text = (p.textContent || '').trim();
      if (!text || text.length > 90 || text.length < 3) return;
      const strongChildren = p.querySelectorAll('strong, b');
      if (strongChildren.length === 1) {
        const strongText = (strongChildren[0].textContent || '').trim();
        if (strongText === text) {
          const id = `doc-heading-${idx}`;
          p.setAttribute('id', id);
          outline.push({ id, level: 2, text });
        }
      }
    });
  }

  const plainText = (rawResult.value || '').trim();
  const words = plainText ? plainText.split(/\s+/).filter(Boolean) : [];
  const wordCount = words.length;
  const charCount = plainText.replace(/\s+/g, '').length;
  const readingMinutes = Math.max(1, Math.ceil(wordCount / 200));

  const previewText = plainText
    .replace(/\s+/g, ' ')
    .slice(0, 180)
    .trim();

  return {
    html: doc.body.innerHTML,
    plainText,
    wordCount,
    charCount,
    readingMinutes,
    previewText,
    outline,
  };
}

export function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(kb >= 100 ? 0 : 1)} KB`;
  const mb = kb / 1024;
  return `${mb.toFixed(2)} MB`;
}

export function formatRelativeDate(timestamp: number): string {
  const now = new Date();
  const date = new Date(timestamp);
  const diffMs = now.getTime() - date.getTime();
  const diffMin = Math.floor(diffMs / 60000);

  if (diffMin < 1) return 'Hozirgina';
  if (diffMin < 60) return `${diffMin} daq avval`;

  const sameDay =
    now.getFullYear() === date.getFullYear() &&
    now.getMonth() === date.getMonth() &&
    now.getDate() === date.getDate();

  const timeStr = date.toLocaleTimeString('uz-UZ', {
    hour: '2-digit',
    minute: '2-digit',
  });

  if (sameDay) return `Bugun, ${timeStr}`;

  const yesterday = new Date(now);
  yesterday.setDate(now.getDate() - 1);
  const isYesterday =
    yesterday.getFullYear() === date.getFullYear() &&
    yesterday.getMonth() === date.getMonth() &&
    yesterday.getDate() === date.getDate();

  if (isYesterday) return `Kecha, ${timeStr}`;

  return date.toLocaleDateString('uz-UZ', {
    day: '2-digit',
    month: 'short',
    year: date.getFullYear() !== now.getFullYear() ? 'numeric' : undefined,
  });
}

export function formatNumber(n: number): string {
  return n.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
}
