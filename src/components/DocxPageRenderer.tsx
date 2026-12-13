import { renderAsync } from 'docx-preview';
import { useEffect, useRef, useState } from 'react';
import { AlertCircle, Loader2 } from 'lucide-react';

interface DocxPageRendererProps {
  buffer: ArrayBuffer;
  zoom: number; // 0 = auto-fit, otherwise percentage (50..200)
  searchQuery: string;
  activeMatchIndex: number;
  onMatchCountChange: (count: number) => void;
  onRendered?: (container: HTMLElement) => void;
}

function clearHighlights(root: HTMLElement) {
  const marks = root.querySelectorAll('mark.osondoc-mark');
  marks.forEach((mark) => {
    const parent = mark.parentNode;
    if (!parent) return;
    parent.replaceChild(document.createTextNode(mark.textContent || ''), mark);
    parent.normalize();
  });
}

function applyHighlights(root: HTMLElement, query: string): HTMLElement[] {
  const trimmed = query.trim();
  if (!trimmed) return [];

  const lowerQuery = trimmed.toLowerCase();
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      if (!node.nodeValue || !node.nodeValue.trim()) {
        return NodeFilter.FILTER_REJECT;
      }
      const parentTag = node.parentElement?.tagName;
      if (parentTag === 'STYLE' || parentTag === 'SCRIPT' || parentTag === 'MARK') {
        return NodeFilter.FILTER_REJECT;
      }
      return node.nodeValue.toLowerCase().includes(lowerQuery)
        ? NodeFilter.FILTER_ACCEPT
        : NodeFilter.FILTER_REJECT;
    },
  });

  const nodesToProcess: Text[] = [];
  let current = walker.nextNode();
  while (current) {
    nodesToProcess.push(current as Text);
    current = walker.nextNode();
  }

  const createdMarks: HTMLElement[] = [];

  for (const textNode of nodesToProcess) {
    const text = textNode.nodeValue || '';
    const lowerText = text.toLowerCase();
    const frag = document.createDocumentFragment();
    let lastIndex = 0;
    let idx = lowerText.indexOf(lowerQuery, lastIndex);

    while (idx !== -1) {
      if (idx > lastIndex) {
        frag.appendChild(document.createTextNode(text.slice(lastIndex, idx)));
      }
      const mark = document.createElement('mark');
      mark.className = 'osondoc-mark';
      mark.textContent = text.slice(idx, idx + trimmed.length);
      frag.appendChild(mark);
      createdMarks.push(mark);

      lastIndex = idx + trimmed.length;
      idx = lowerText.indexOf(lowerQuery, lastIndex);
    }

    if (lastIndex < text.length) {
      frag.appendChild(document.createTextNode(text.slice(lastIndex)));
    }

    textNode.parentNode?.replaceChild(frag, textNode);
  }

  return createdMarks;
}

export function DocxPageRenderer({
  buffer,
  zoom,
  searchQuery,
  activeMatchIndex,
  onMatchCountChange,
  onRendered,
}: DocxPageRendererProps) {
  const viewportRef = useRef<HTMLDivElement>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  const [rendering, setRendering] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [naturalSize, setNaturalSize] = useState({ width: 816, height: 1056 });
  const [viewportWidth, setViewportWidth] = useState(900);
  const marksRef = useRef<HTMLElement[]>([]);

  // Observe available width for crisp auto-fit scaling on mobile & desktop
  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;

    const updateWidth = () => {
      setViewportWidth(el.clientWidth);
    };
    updateWidth();

    const observer = new ResizeObserver(updateWidth);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  // Render exact Word layout via docx-preview
  useEffect(() => {
    let cancelled = false;
    const stage = stageRef.current;
    if (!stage) return;

    setRendering(true);
    setError(null);
    stage.innerHTML = '';
    marksRef.current = [];

    renderAsync(buffer.slice(0), stage, undefined, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      ignoreLastRenderedPageBreak: true,
      experimental: false,
      trimXmlDeclaration: true,
      useBase64URL: true,
    })
      .then(() => {
        if (cancelled || !stage) return;
        setRendering(false);

        // Measure the natural rendered width & height of the Word pages
        requestAnimationFrame(() => {
          if (cancelled || !stage) return;
          const firstPage = stage.querySelector('section.docx') as HTMLElement | null;
          const wrapper = stage.querySelector('.docx-wrapper') as HTMLElement | null;
          const measuredWidth = firstPage ? firstPage.offsetWidth : 816;
          const measuredHeight = wrapper ? wrapper.scrollHeight : stage.scrollHeight;
          setNaturalSize({
            width: Math.max(measuredWidth, 320),
            height: Math.max(measuredHeight, 400),
          });
          onRendered?.(stage);
        });
      })
      .catch(() => {
        if (cancelled) return;
        setRendering(false);
        setError(
          "Asl sahifa ko'rinishini yuklashda xatolik yuz berdi. O'qish rejimidan foydalanishingiz mumkin."
        );
      });

    return () => {
      cancelled = true;
    };
  }, [buffer, onRendered]);

  // Apply search highlights inside rendered Word DOM
  useEffect(() => {
    const stage = stageRef.current;
    if (!stage || rendering) return;

    clearHighlights(stage);
    const marks = applyHighlights(stage, searchQuery);
    marksRef.current = marks;
    onMatchCountChange(marks.length);
  }, [searchQuery, rendering, onMatchCountChange]);

  // Highlight and scroll to the active search match
  useEffect(() => {
    const marks = marksRef.current;
    marks.forEach((m) => m.classList.remove('osondoc-mark-active'));
    if (marks.length === 0) return;

    const clamped = ((activeMatchIndex % marks.length) + marks.length) % marks.length;
    const active = marks[clamped];
    if (active) {
      active.classList.add('osondoc-mark-active');
      active.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }, [activeMatchIndex, searchQuery]);

  // Compute effective scale: auto-fit fits nicely inside viewport with subtle side breathing room
  const availableWidth = Math.max(280, viewportWidth - 24);
  const autoScale = Math.min(1, availableWidth / naturalSize.width);
  const scale = zoom === 0 ? autoScale : zoom / 100;

  const scaledWidth = Math.round(naturalSize.width * scale);
  const scaledHeight = Math.round(naturalSize.height * scale);

  return (
    <div ref={viewportRef} className="w-full overflow-x-auto pb-12">
      {rendering && (
        <div className="flex flex-col items-center justify-center py-24 gap-3 text-slate-500 dark:text-slate-400">
          <Loader2 className="w-6 h-6 animate-spin text-blue-600 dark:text-blue-400" />
          <p className="text-sm font-medium">Asl sahifa tayyorlanmoqda...</p>
        </div>
      )}

      {error && (
        <div className="max-w-lg mx-auto my-12 p-5 rounded-xl border border-red-200 dark:border-red-900/60 bg-red-50/70 dark:bg-red-950/30 text-red-800 dark:text-red-200 flex items-start gap-3">
          <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
          <p className="text-sm leading-relaxed">{error}</p>
        </div>
      )}

      <div
        className="mx-auto transition-[height] duration-150"
        style={{
          width: rendering ? '100%' : `${Math.max(scaledWidth, 280)}px`,
          minHeight: rendering ? '0px' : `${scaledHeight}px`,
          display: error ? 'none' : 'block',
        }}
      >
        <div
          ref={stageRef}
          className="docx-preview-stage origin-top-left"
          style={{
            width: `${naturalSize.width}px`,
            transform: `scale(${scale})`,
            transformOrigin: 'top left',
            visibility: rendering ? 'hidden' : 'visible',
          }}
        />
      </div>
    </div>
  );
}
