import {
  ArrowLeft,
  ArrowUp,
  BookOpen,
  Check,
  ChevronDown,
  ChevronUp,
  Copy,
  Download,
  FileText,
  List,
  Minus,
  Plus,
  Printer,
  Search,
  SlidersHorizontal,
  Star,
  X,
} from 'lucide-react';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { formatFileSize, formatNumber } from '../lib/docxEngine';
import type {
  FontFamilyMode,
  OutlineItem,
  ParsedDoc,
  ReaderPreferences,
  ReaderTheme,
  ViewMode,
} from '../types';
import { DocxPageRenderer } from './DocxPageRenderer';

interface DocumentReaderProps {
  docId: string;
  fileName: string;
  fileSize: number;
  favorite: boolean;
  buffer: ArrayBuffer;
  parsed: ParsedDoc;
  prefs: ReaderPreferences;
  onUpdatePrefs: (patch: Partial<ReaderPreferences>) => void;
  onToggleFavorite: () => void;
  onClose: () => void;
  onOpenAnotherFile: () => void;
  onToast: (message: string) => void;
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function highlightHtmlContent(
  html: string,
  query: string
): { highlightedHtml: string; matchCount: number } {
  const trimmed = query.trim();
  if (!trimmed) return { highlightedHtml: html, matchCount: 0 };

  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');
  const regex = new RegExp(escapeRegExp(trimmed), 'gi');
  let count = 0;

  const walker = document.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];
  let node = walker.nextNode();
  while (node) {
    if (node.nodeValue && regex.test(node.nodeValue)) {
      textNodes.push(node as Text);
    }
    regex.lastIndex = 0;
    node = walker.nextNode();
  }

  for (const textNode of textNodes) {
    const val = textNode.nodeValue || '';
    const frag = doc.createDocumentFragment();
    let lastIdx = 0;
    regex.lastIndex = 0;
    let match = regex.exec(val);

    while (match) {
      if (match.index > lastIdx) {
        frag.appendChild(doc.createTextNode(val.slice(lastIdx, match.index)));
      }
      const mark = doc.createElement('mark');
      mark.className = 'osondoc-mark';
      mark.dataset.matchIdx = String(count);
      mark.textContent = match[0];
      frag.appendChild(mark);
      count += 1;
      lastIdx = match.index + match[0].length;
      match = regex.exec(val);
    }

    if (lastIdx < val.length) {
      frag.appendChild(doc.createTextNode(val.slice(lastIdx)));
    }
    textNode.parentNode?.replaceChild(frag, textNode);
  }

  return { highlightedHtml: doc.body.innerHTML, matchCount: count };
}

export function DocumentReader({
  fileName,
  fileSize,
  favorite,
  buffer,
  parsed,
  prefs,
  onUpdatePrefs,
  onToggleFavorite,
  onClose,
  onOpenAnotherFile,
  onToast,
}: DocumentReaderProps) {
  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIndex, setActiveMatchIndex] = useState(0);
  const [pageMatchCount, setPageMatchCount] = useState(0);
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [desktopOutlineVisible, setDesktopOutlineVisible] = useState(
    parsed.outline.length > 0
  );
  const [activeHeadingId, setActiveHeadingId] = useState<string>(
    parsed.outline[0]?.id || ''
  );
  const [appearanceOpen, setAppearanceOpen] = useState(false);
  const [copied, setCopied] = useState(false);
  const [scrollProgress, setScrollProgress] = useState(0);

  const searchInputRef = useRef<HTMLInputElement>(null);
  const readerBodyRef = useRef<HTMLDivElement>(null);
  const pageStageRef = useRef<HTMLElement | null>(null);
  const appearanceRef = useRef<HTMLDivElement>(null);

  // Compute highlighted HTML for Reflowable Reading Mode
  const { highlightedHtml, matchCount: readerMatchCount } = useMemo(() => {
    if (prefs.viewMode !== 'reader' || !searchQuery.trim()) {
      return { highlightedHtml: parsed.html, matchCount: 0 };
    }
    return highlightHtmlContent(parsed.html, searchQuery);
  }, [parsed.html, prefs.viewMode, searchQuery]);

  const totalMatches =
    prefs.viewMode === 'reader' ? readerMatchCount : pageMatchCount;

  // Reset active match index when query or mode changes
  useEffect(() => {
    setActiveMatchIndex(0);
  }, [searchQuery, prefs.viewMode]);

  // Scroll to active match in Reader mode
  useEffect(() => {
    if (prefs.viewMode !== 'reader') return;
    const container = readerBodyRef.current;
    if (!container) return;

    const marks = container.querySelectorAll('mark.osondoc-mark');
    marks.forEach((m) => m.classList.remove('osondoc-mark-active'));
    if (marks.length === 0) return;

    const clamped =
      ((activeMatchIndex % marks.length) + marks.length) % marks.length;
    const active = marks[clamped] as HTMLElement | undefined;
    if (active) {
      active.classList.add('osondoc-mark-active');
      active.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }, [activeMatchIndex, highlightedHtml, prefs.viewMode]);

  // Track scroll progress & active heading
  useEffect(() => {
    const onScroll = () => {
      const scrollTop = window.scrollY;
      const docHeight =
        document.documentElement.scrollHeight - window.innerHeight;
      const pct = docHeight > 0 ? Math.min(100, Math.max(0, (scrollTop / docHeight) * 100)) : 0;
      setScrollProgress(pct);

      if (prefs.viewMode === 'reader' && parsed.outline.length > 0) {
        let currentId = parsed.outline[0].id;
        for (const item of parsed.outline) {
          const el = document.getElementById(item.id);
          if (el && el.getBoundingClientRect().top <= 140) {
            currentId = item.id;
          }
        }
        setActiveHeadingId(currentId);
      }
    };

    window.addEventListener('scroll', onScroll, { passive: true });
    onScroll();
    return () => window.removeEventListener('scroll', onScroll);
  }, [parsed.outline, prefs.viewMode]);

  // Keyboard shortcuts: Ctrl/Cmd+F for in-document search, Escape to close panels
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        setSearchOpen(true);
        requestAnimationFrame(() => searchInputRef.current?.focus());
      } else if (e.key === 'Escape') {
        if (appearanceOpen) setAppearanceOpen(false);
        else if (outlineOpen) setOutlineOpen(false);
        else if (searchOpen) {
          setSearchOpen(false);
          setSearchQuery('');
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [appearanceOpen, outlineOpen, searchOpen]);

  // Close appearance popover on outside click
  useEffect(() => {
    if (!appearanceOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if (
        appearanceRef.current &&
        !appearanceRef.current.contains(e.target as Node)
      ) {
        setAppearanceOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [appearanceOpen]);

  const handleJumpToHeading = useCallback(
    (item: OutlineItem) => {
      setActiveHeadingId(item.id);
      setOutlineOpen(false);

      if (prefs.viewMode === 'reader') {
        const target = document.getElementById(item.id);
        if (target) {
          const top = target.getBoundingClientRect().top + window.scrollY - 90;
          window.scrollTo({ top: Math.max(0, top), behavior: 'smooth' });
        }
      } else if (pageStageRef.current) {
        // Locate matching text node inside docx-preview rendered pages
        const normalizedTarget = item.text.trim().toLowerCase();
        const paragraphs = Array.from(
          pageStageRef.current.querySelectorAll('p, h1, h2, h3, h4, span')
        );
        const found = paragraphs.find((el) =>
          (el.textContent || '').trim().toLowerCase().includes(normalizedTarget)
        );
        if (found) {
          found.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
      }
    },
    [prefs.viewMode]
  );

  const handleCopyText = async () => {
    try {
      await navigator.clipboard.writeText(parsed.plainText);
      setCopied(true);
      onToast("Hujjat matni buferga nusxalandi");
      setTimeout(() => setCopied(false), 2000);
    } catch {
      onToast("Matnni nusxalab bo'lmadi");
    }
  };

  const handleDownloadDocx = () => {
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName.endsWith('.docx') ? fileName : `${fileName}.docx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    onToast("Fayl yuklab olindi");
  };

  const handlePrint = () => {
    window.print();
  };

  const handlePageRendered = useCallback((el: HTMLElement) => {
    pageStageRef.current = el;
  }, []);

  const handlePageMatchCount = useCallback((count: number) => {
    setPageMatchCount(count);
  }, []);

  const isSepia = prefs.theme === 'sepia';

  const canvasClass = isSepia
    ? 'sepia-surface bg-[#F3EDE2] text-[#292524]'
    : 'bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100';

  const barClass = isSepia
    ? 'bg-[#FAF6EE]/95 border-[#E2D9C8] text-[#292524]'
    : 'bg-white/95 dark:bg-slate-900/95 border-slate-200 dark:border-slate-800 text-slate-900 dark:text-slate-100';

  const paperClass = isSepia
    ? 'bg-[#FAF6EE] border-[#E2D9C8] text-[#292524]'
    : 'bg-white dark:bg-slate-900 border-slate-200/90 dark:border-slate-800 text-slate-900 dark:text-slate-100';

  const mutedTextClass = isSepia
    ? 'text-[#78716C]'
    : 'text-slate-500 dark:text-slate-400';

  const zoomLabel = prefs.pageZoom === 0 ? 'Mos' : `${prefs.pageZoom}%`;

  const stepZoom = (delta: number) => {
    const current = prefs.pageZoom === 0 ? 100 : prefs.pageZoom;
    const next = Math.min(200, Math.max(50, current + delta));
    onUpdatePrefs({ pageZoom: next });
  };

  const themes: { id: ReaderTheme; label: string; swatch: string }[] = [
    { id: 'light', label: "Yorug'", swatch: 'bg-white border-slate-300' },
    { id: 'sepia', label: 'Sepiya', swatch: 'bg-[#F3EDE2] border-[#D6CBB8]' },
    { id: 'dark', label: 'Tungi', swatch: 'bg-slate-900 border-slate-700' },
  ];

  const fonts: { id: FontFamilyMode; label: string }[] = [
    { id: 'serif', label: 'Kitob' },
    { id: 'sans', label: 'Zamonaviy' },
  ];

  const modes: { id: ViewMode; label: string }[] = [
    { id: 'reader', label: "O'qish rejimi" },
    { id: 'page', label: 'Asl sahifa' },
  ];

  return (
    <div className={`min-h-screen flex flex-col transition-colors duration-200 ${canvasClass}`}>
      {/* Sticky Top Reader Bar */}
      <header
        className={`no-print sticky top-0 z-30 border-b backdrop-blur-md transition-colors ${barClass}`}
      >
        <div className="max-w-[1440px] mx-auto px-3 sm:px-5 h-14 flex items-center justify-between gap-3">
          {/* Left: Back + Title + Unboxed Metadata */}
          <div className="flex items-center gap-2 sm:gap-3 min-w-0 flex-1">
            <button
              type="button"
              onClick={onClose}
              aria-label="Kutubxonaga qaytish"
              className="min-h-[44px] min-w-[44px] -ml-1.5 inline-flex items-center justify-center rounded-lg text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors shrink-0"
            >
              <ArrowLeft className="w-5 h-5" />
            </button>

            <div className="min-w-0">
              <h1 className="text-sm sm:text-base font-semibold truncate leading-tight">
                {fileName}
              </h1>
              <div
                className={`flex items-center gap-1.5 text-xs font-mono tabular-nums truncate ${mutedTextClass}`}
              >
                <span>{formatNumber(parsed.wordCount)} so&apos;z</span>
                <span aria-hidden="true">·</span>
                <span>{parsed.readingMinutes} daq</span>
                <span className="hidden sm:inline" aria-hidden="true">
                  ·
                </span>
                <span className="hidden sm:inline">{formatFileSize(fileSize)}</span>
              </div>
            </div>
          </div>

          {/* Center: View Mode Segmented Switcher (Desktop/Tablet) */}
          <div
            role="tablist"
            aria-label="Ko'rinish rejimi"
            className={`hidden md:flex items-center p-1 rounded-lg border shrink-0 ${
              isSepia
                ? 'bg-[#EAE2D3] border-[#DDD2BE]'
                : 'bg-slate-100 dark:bg-slate-800/90 border-slate-200/70 dark:border-slate-700/70'
            }`}
          >
            {modes.map((m) => {
              const active = prefs.viewMode === m.id;
              return (
                <button
                  key={m.id}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => onUpdatePrefs({ viewMode: m.id })}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                    active
                      ? isSepia
                        ? 'bg-[#FAF6EE] text-[#1C1917] shadow-xs'
                        : 'bg-white dark:bg-slate-950 text-slate-900 dark:text-slate-100 shadow-xs'
                      : isSepia
                        ? 'text-[#57534E] hover:text-[#1C1917]'
                        : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                  }`}
                >
                  {m.label}
                </button>
              );
            })}
          </div>

          {/* Right: Reader Controls */}
          <div className="flex items-center gap-1 sm:gap-1.5 shrink-0">
            {parsed.outline.length > 0 && (
              <button
                type="button"
                onClick={() => setDesktopOutlineVisible((v) => !v)}
                title="Mundarija"
                aria-label="Mundarijani ko'rsatish"
                className={`hidden lg:inline-flex items-center gap-1.5 px-2.5 h-9 rounded-lg text-xs font-medium transition-colors whitespace-nowrap ${
                  desktopOutlineVisible
                    ? 'bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300'
                    : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <List className="w-4 h-4" />
                <span>Mundarija</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => {
                setSearchOpen((prev) => {
                  const next = !prev;
                  if (next) {
                    requestAnimationFrame(() => searchInputRef.current?.focus());
                  } else {
                    setSearchQuery('');
                  }
                  return next;
                });
              }}
              title="Matndan qidirish (Ctrl+F)"
              aria-label="Matndan qidirish"
              className={`hidden md:inline-flex min-h-[40px] min-w-[40px] items-center justify-center rounded-lg transition-colors ${
                searchOpen
                  ? 'bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300'
                  : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <Search className="w-4 h-4" />
            </button>

            <button
              type="button"
              onClick={onToggleFavorite}
              title={favorite ? "Saqlanganlardan olish" : "Saqlanganlarga qo'shish"}
              aria-label="Saqlanganlarga qo'shish"
              className="min-h-[44px] min-w-[44px] md:min-h-[40px] md:min-w-[40px] inline-flex items-center justify-center rounded-lg text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
            >
              <Star
                className={`w-4 h-4 ${
                  favorite
                    ? 'fill-amber-400 text-amber-500'
                    : ''
                }`}
              />
            </button>

            {/* Appearance & Actions Popover Trigger */}
            <div className="relative" ref={appearanceRef}>
              <button
                type="button"
                onClick={() => setAppearanceOpen((v) => !v)}
                title="Ko'rinish sozlamalari"
                aria-label="Ko'rinish sozlamalari"
                className={`min-h-[44px] min-w-[44px] md:min-h-[40px] md:min-w-[40px] inline-flex items-center justify-center rounded-lg transition-colors ${
                  appearanceOpen
                    ? 'bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300'
                    : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <SlidersHorizontal className="w-4 h-4" />
              </button>

              {appearanceOpen && (
                <div
                  className={`absolute right-0 mt-2 w-72 rounded-2xl border p-4 shadow-xl z-50 ${
                    isSepia
                      ? 'bg-[#FAF6EE] border-[#DED3BE] text-[#292524]'
                      : 'bg-white dark:bg-slate-900 border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100'
                  }`}
                >
                  {/* Theme selection */}
                  <div className="mb-4">
                    <p className={`text-xs font-medium mb-2 ${mutedTextClass}`}>
                      O&apos;qish mavzusi
                    </p>
                    <div className="grid grid-cols-3 gap-2">
                      {themes.map((t) => {
                        const active = prefs.theme === t.id;
                        return (
                          <button
                            key={t.id}
                            type="button"
                            onClick={() => onUpdatePrefs({ theme: t.id })}
                            className={`flex flex-col items-center gap-1.5 py-2 px-2 rounded-xl border text-xs font-medium transition-colors ${
                              active
                                ? 'border-blue-600 bg-blue-50/70 dark:bg-blue-950/50 text-blue-700 dark:text-blue-300'
                                : isSepia
                                  ? 'border-[#DED3BE] hover:bg-[#F0E8D9]'
                                  : 'border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800'
                            }`}
                          >
                            <span
                              className={`w-5 h-5 rounded-full border ${t.swatch}`}
                            />
                            <span>{t.label}</span>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {/* Reader mode font controls OR Page mode zoom controls */}
                  {prefs.viewMode === 'reader' ? (
                    <>
                      <div className="mb-4">
                        <div className="flex items-center justify-between mb-2">
                          <span className={`text-xs font-medium ${mutedTextClass}`}>
                            Shrift o&apos;lchami
                          </span>
                          <span className="text-xs font-mono tabular-nums font-medium">
                            {prefs.fontSize}px
                          </span>
                        </div>
                        <div className="grid grid-cols-3 gap-2">
                          <button
                            type="button"
                            onClick={() =>
                              onUpdatePrefs({
                                fontSize: Math.max(14, prefs.fontSize - 2),
                              })
                            }
                            disabled={prefs.fontSize <= 14}
                            className="h-9 rounded-lg border border-slate-200 dark:border-slate-700 flex items-center justify-center text-sm font-medium hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
                          >
                            A-
                          </button>
                          <button
                            type="button"
                            onClick={() => onUpdatePrefs({ fontSize: 18 })}
                            className="h-9 rounded-lg border border-slate-200 dark:border-slate-700 flex items-center justify-center text-xs font-medium hover:bg-slate-50 dark:hover:bg-slate-800"
                          >
                            Standart
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              onUpdatePrefs({
                                fontSize: Math.min(26, prefs.fontSize + 2),
                              })
                            }
                            disabled={prefs.fontSize >= 26}
                            className="h-9 rounded-lg border border-slate-200 dark:border-slate-700 flex items-center justify-center text-sm font-medium hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
                          >
                            A+
                          </button>
                        </div>
                      </div>

                      <div className="mb-4">
                        <p className={`text-xs font-medium mb-2 ${mutedTextClass}`}>
                          Shrift turi
                        </p>
                        <div className="grid grid-cols-2 gap-2">
                          {fonts.map((f) => {
                            const active = prefs.fontFamily === f.id;
                            return (
                              <button
                                key={f.id}
                                type="button"
                                onClick={() => onUpdatePrefs({ fontFamily: f.id })}
                                className={`h-9 rounded-lg border text-xs font-medium transition-colors ${
                                  f.id === 'serif' ? 'font-serif' : 'font-sans'
                                } ${
                                  active
                                    ? 'border-blue-600 bg-blue-50/70 dark:bg-blue-950/50 text-blue-700 dark:text-blue-300'
                                    : 'border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800'
                                }`}
                              >
                                {f.label}
                              </button>
                            );
                          })}
                        </div>
                      </div>
                    </>
                  ) : (
                    <div className="mb-4">
                      <div className="flex items-center justify-between mb-2">
                        <span className={`text-xs font-medium ${mutedTextClass}`}>
                          Sahifa masshtabi
                        </span>
                        <span className="text-xs font-mono tabular-nums font-medium">
                          {zoomLabel}
                        </span>
                      </div>
                      <div className="grid grid-cols-3 gap-2">
                        <button
                          type="button"
                          onClick={() => stepZoom(-15)}
                          className="h-9 rounded-lg border border-slate-200 dark:border-slate-700 flex items-center justify-center hover:bg-slate-50 dark:hover:bg-slate-800"
                          aria-label="Kichiklashtirish"
                        >
                          <Minus className="w-4 h-4" />
                        </button>
                        <button
                          type="button"
                          onClick={() => onUpdatePrefs({ pageZoom: 0 })}
                          className={`h-9 rounded-lg border text-xs font-medium ${
                            prefs.pageZoom === 0
                              ? 'border-blue-600 bg-blue-50/70 dark:bg-blue-950/50 text-blue-700 dark:text-blue-300'
                              : 'border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800'
                          }`}
                        >
                          Ekranga mos
                        </button>
                        <button
                          type="button"
                          onClick={() => stepZoom(15)}
                          className="h-9 rounded-lg border border-slate-200 dark:border-slate-700 flex items-center justify-center hover:bg-slate-50 dark:hover:bg-slate-800"
                          aria-label="Kattalashtirish"
                        >
                          <Plus className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  )}

                  {/* Quick Document Actions */}
                  <div className="pt-3 border-t border-slate-200 dark:border-slate-800 flex flex-col gap-1">
                    <button
                      type="button"
                      onClick={() => {
                        handleCopyText();
                        setAppearanceOpen(false);
                      }}
                      className="w-full h-9 px-2.5 rounded-lg text-xs font-medium flex items-center gap-2.5 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors text-left"
                    >
                      {copied ? (
                        <Check className="w-4 h-4 text-emerald-600" />
                      ) : (
                        <Copy className="w-4 h-4 text-slate-500" />
                      )}
                      <span>Butun matnni nusxalash</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        handleDownloadDocx();
                        setAppearanceOpen(false);
                      }}
                      className="w-full h-9 px-2.5 rounded-lg text-xs font-medium flex items-center gap-2.5 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors text-left"
                    >
                      <Download className="w-4 h-4 text-slate-500" />
                      <span>DOCX faylni yuklab olish</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setAppearanceOpen(false);
                        onOpenAnotherFile();
                      }}
                      className="w-full h-9 px-2.5 rounded-lg text-xs font-medium flex items-center gap-2.5 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors text-left"
                    >
                      <FileText className="w-4 h-4 text-slate-500" />
                      <span>Boshqa fayl ochish</span>
                    </button>
                  </div>
                </div>
              )}
            </div>

            <button
              type="button"
              onClick={handlePrint}
              className="hidden sm:inline-flex items-center gap-1.5 h-9 px-3.5 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-xs font-medium transition-colors whitespace-nowrap shrink-0"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>Chop etish / PDF</span>
            </button>
          </div>
        </div>

        {/* Subtle Reading Progress Bar */}
        <div className="h-[2px] w-full bg-transparent overflow-hidden">
          <div
            className="h-full bg-blue-600 dark:bg-blue-400 transition-[width] duration-150"
            style={{ width: `${scrollProgress}%` }}
          />
        </div>

        {/* Inline In-Document Search Bar */}
        {searchOpen && (
          <div
            className={`border-t px-3 sm:px-5 py-2.5 ${
              isSepia
                ? 'bg-[#F5EFE4] border-[#E2D9C8]'
                : 'bg-slate-50 dark:bg-slate-900 border-slate-200 dark:border-slate-800'
            }`}
          >
            <div className="max-w-2xl mx-auto flex items-center gap-2">
              <div className="relative flex-1">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && totalMatches > 0) {
                      setActiveMatchIndex((i) =>
                        e.shiftKey
                          ? (i - 1 + totalMatches) % totalMatches
                          : (i + 1) % totalMatches
                      );
                    }
                  }}
                  placeholder="Hujjat ichidan so'z yoki ibora qidiring..."
                  className={`w-full h-10 pl-9 pr-24 rounded-lg border text-sm focus:outline-none focus:ring-2 focus:ring-blue-600/30 focus:border-blue-600 ${
                    isSepia
                      ? 'bg-[#FAF6EE] border-[#D6CBB8] text-[#292524] placeholder:text-[#A8A29E]'
                      : 'bg-white dark:bg-slate-950 border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100 placeholder:text-slate-400'
                  }`}
                />
                {searchQuery.trim() && (
                  <span
                    className={`absolute right-3 top-1/2 -translate-y-1/2 text-xs font-mono tabular-nums ${mutedTextClass}`}
                  >
                    {totalMatches > 0
                      ? `${activeMatchIndex + 1} / ${totalMatches}`
                      : 'Topilmadi'}
                  </span>
                )}
              </div>

              <button
                type="button"
                disabled={totalMatches === 0}
                onClick={() =>
                  setActiveMatchIndex(
                    (i) => (i - 1 + totalMatches) % totalMatches
                  )
                }
                aria-label="Oldingi natija"
                className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-35"
              >
                <ChevronUp className="w-4 h-4" />
              </button>
              <button
                type="button"
                disabled={totalMatches === 0}
                onClick={() =>
                  setActiveMatchIndex((i) => (i + 1) % totalMatches)
                }
                aria-label="Keyingi natija"
                className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-35"
              >
                <ChevronDown className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => {
                  setSearchOpen(false);
                  setSearchQuery('');
                }}
                aria-label="Qidiruvni yopish"
                className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          </div>
        )}
      </header>

      {/* Main Content Grid: Optional Desktop Outline Sidebar + Document Viewport */}
      <div className="flex-1 w-full max-w-[1440px] mx-auto flex items-start">
        {/* Desktop Collapsible Outline Sidebar */}
        {parsed.outline.length > 0 && desktopOutlineVisible && (
          <aside
            aria-label="Hujjat mundarijasi"
            className={`no-print hidden lg:block w-64 shrink-0 sticky top-14 h-[calc(100vh-3.5rem)] overflow-y-auto border-r px-4 py-6 ${
              isSepia
                ? 'border-[#E2D9C8] bg-[#F5EFE4]/60'
                : 'border-slate-200/80 dark:border-slate-800/80 bg-slate-50/70 dark:bg-slate-950/70'
            }`}
          >
            <div className="flex items-center justify-between mb-3 px-2">
              <h2 className="text-xs font-semibold tracking-tight text-slate-700 dark:text-slate-300">
                Mundarija
              </h2>
              <span className={`text-xs font-mono tabular-nums ${mutedTextClass}`}>
                {parsed.outline.length}
              </span>
            </div>
            <nav className="space-y-0.5">
              {parsed.outline.map((item) => {
                const isActive = activeHeadingId === item.id;
                const indent =
                  item.level <= 1
                    ? 'pl-2'
                    : item.level === 2
                      ? 'pl-5'
                      : 'pl-8';
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => handleJumpToHeading(item)}
                    className={`w-full text-left py-1.5 pr-2 ${indent} rounded-lg text-[13px] leading-snug transition-colors line-clamp-2 ${
                      isActive
                        ? 'bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300 font-medium'
                        : isSepia
                          ? 'text-[#57534E] hover:bg-[#EAE2D3]/70 hover:text-[#1C1917]'
                          : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/60 dark:hover:bg-slate-800/70 hover:text-slate-900 dark:hover:text-slate-100'
                    }`}
                  >
                    {item.text}
                  </button>
                );
              })}
            </nav>
          </aside>
        )}

        {/* Document Reading Stage */}
        <main className="flex-1 min-w-0 px-3 sm:px-6 lg:px-10 py-6 sm:py-10 pb-24 md:pb-16">
          {prefs.viewMode === 'reader' ? (
            <article
              className={`print-only-full max-w-[780px] mx-auto rounded-2xl border px-5 py-7 sm:px-12 sm:py-12 transition-colors ${paperClass}`}
            >
              {parsed.html.trim() ? (
                <div
                  ref={readerBodyRef}
                  className={`osondoc-prose ${
                    prefs.fontFamily === 'sans' ? 'font-mode-sans' : ''
                  }`}
                  style={{ fontSize: `${prefs.fontSize}px` }}
                  dangerouslySetInnerHTML={{ __html: highlightedHtml }}
                />
              ) : (
                <div className="py-16 text-center">
                  <p className={`text-sm ${mutedTextClass}`}>
                    Ushbu hujjatda o&apos;qiladigan matn topilmadi. Rasm yoki maxsus bloklarni ko&apos;rish uchun &ldquo;Asl sahifa&rdquo; rejimiga o&apos;ting.
                  </p>
                  <button
                    type="button"
                    onClick={() => onUpdatePrefs({ viewMode: 'page' })}
                    className="mt-4 px-4 py-2 rounded-lg bg-blue-700 text-white text-xs font-medium hover:bg-blue-800"
                  >
                    Asl sahifa rejimiga o&apos;tish
                  </button>
                </div>
              )}
            </article>
          ) : (
            <div className="print-only-full">
              {/* Compact zoom bar in Page Mode */}
              <div className="no-print max-w-[840px] mx-auto mb-5 flex items-center justify-between gap-3 px-1">
                <p className={`text-xs ${mutedTextClass}`}>
                  Word asl sahifa maketi
                </p>
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => stepZoom(-15)}
                    aria-label="Kichiklashtirish"
                    className="h-8 w-8 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 inline-flex items-center justify-center hover:bg-slate-50 dark:hover:bg-slate-800"
                  >
                    <Minus className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onUpdatePrefs({ pageZoom: 0 })}
                    className="h-8 px-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-mono tabular-nums hover:bg-slate-50 dark:hover:bg-slate-800"
                  >
                    {zoomLabel}
                  </button>
                  <button
                    type="button"
                    onClick={() => stepZoom(15)}
                    aria-label="Kattalashtirish"
                    className="h-8 w-8 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 inline-flex items-center justify-center hover:bg-slate-50 dark:hover:bg-slate-800"
                  >
                    <Plus className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>

              <DocxPageRenderer
                buffer={buffer}
                zoom={prefs.pageZoom}
                searchQuery={searchQuery}
                activeMatchIndex={activeMatchIndex}
                onMatchCountChange={handlePageMatchCount}
                onRendered={handlePageRendered}
              />
            </div>
          )}

          {/* End-of-document quiet summary & quick actions */}
          <footer className="no-print max-w-[780px] mx-auto mt-8 pt-6 border-t border-slate-200/80 dark:border-slate-800 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
            <div className={`flex flex-wrap items-center gap-2 text-xs font-mono tabular-nums ${mutedTextClass}`}>
              <span>{formatNumber(parsed.wordCount)} so&apos;z</span>
              <span aria-hidden="true">·</span>
              <span>{formatNumber(parsed.charCount)} belgi</span>
              <span aria-hidden="true">·</span>
              <span>~{parsed.readingMinutes} daqiqa o&apos;qish</span>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleCopyText}
                className="h-9 px-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium inline-flex items-center gap-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
              >
                {copied ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
                <span>{copied ? 'Nusxalandi' : 'Matnni nusxalash'}</span>
              </button>
              <button
                type="button"
                onClick={() => window.scrollTo({ top: 0, behavior: 'smooth' })}
                className="h-9 px-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium inline-flex items-center gap-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
              >
                <ArrowUp className="w-3.5 h-3.5" />
                <span>Yuqoriga</span>
              </button>
            </div>
          </footer>
        </main>
      </div>

      {/* Mobile Bottom Thumb-Zone Action Bar (<= 15% sticky viewport cap) */}
      <nav
        aria-label="Hujjat amallari"
        className={`no-print md:hidden fixed bottom-0 left-0 right-0 z-30 border-t backdrop-blur-md ${barClass}`}
      >
        <div className="grid grid-cols-4 h-14">
          <button
            type="button"
            onClick={() =>
              onUpdatePrefs({
                viewMode: prefs.viewMode === 'reader' ? 'page' : 'reader',
              })
            }
            className="flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium text-blue-700 dark:text-blue-400"
          >
            {prefs.viewMode === 'reader' ? (
              <FileText className="w-5 h-5" />
            ) : (
              <BookOpen className="w-5 h-5" />
            )}
            <span>{prefs.viewMode === 'reader' ? 'Asl sahifa' : "O'qish"}</span>
          </button>

          <button
            type="button"
            onClick={() => {
              setSearchOpen((prev) => {
                const next = !prev;
                if (next) requestAnimationFrame(() => searchInputRef.current?.focus());
                else setSearchQuery('');
                return next;
              });
            }}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium ${
              searchOpen ? 'text-blue-700 dark:text-blue-400' : mutedTextClass
            }`}
          >
            <Search className="w-5 h-5" />
            <span>Qidirish</span>
          </button>

          <button
            type="button"
            onClick={() => {
              if (parsed.outline.length === 0) {
                onToast("Bu hujjatda sarlavhalar topilmadi");
                return;
              }
              setOutlineOpen(true);
            }}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium ${
              outlineOpen ? 'text-blue-700 dark:text-blue-400' : mutedTextClass
            }`}
          >
            <List className="w-5 h-5" />
            <span>Mundarija</span>
          </button>

          <button
            type="button"
            onClick={handlePrint}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium ${mutedTextClass}`}
          >
            <Printer className="w-5 h-5" />
            <span>PDF / Print</span>
          </button>
        </div>
      </nav>

      {/* Mobile Bottom Sheet for Document Outline */}
      {outlineOpen && (
        <div
          className="no-print fixed inset-0 z-50 md:hidden flex items-end bg-black/50 backdrop-blur-xs"
          onClick={() => setOutlineOpen(false)}
        >
          <div
            className={`w-full max-h-[75vh] rounded-t-3xl border-t p-5 flex flex-col ${
              isSepia
                ? 'bg-[#FAF6EE] border-[#DED3BE] text-[#292524]'
                : 'bg-white dark:bg-slate-900 border-slate-200 dark:border-slate-800 text-slate-900 dark:text-slate-100'
            }`}
            onClick={(e) => e.stopPropagation()}
          >
            <div className="w-10 h-1.5 rounded-full bg-slate-300 dark:bg-slate-700 mx-auto mb-4" />
            <div className="flex items-center justify-between mb-3">
              <h2 className="text-base font-semibold">Mundarija</h2>
              <button
                type="button"
                onClick={() => setOutlineOpen(false)}
                aria-label="Yopish"
                className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded-lg"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="overflow-y-auto space-y-1 pb-4">
              {parsed.outline.map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => handleJumpToHeading(item)}
                  className={`w-full text-left py-3 px-3 rounded-xl text-sm transition-colors ${
                    activeHeadingId === item.id
                      ? 'bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-300 font-medium'
                      : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                  style={{ paddingLeft: `${12 + Math.max(0, item.level - 1) * 14}px` }}
                >
                  {item.text}
                </button>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
