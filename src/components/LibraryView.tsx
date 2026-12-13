import {
  AlertCircle,
  BookOpen,
  Download,
  FileText,
  FolderOpen,
  Loader2,
  Moon,
  Search,
  Star,
  Sun,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useMemo, useState } from 'react';
import {
  formatFileSize,
  formatNumber,
  formatRelativeDate,
} from '../lib/docxEngine';
import { SAMPLE_DOCUMENTS, type SampleDocDescriptor } from '../lib/sampleDocx';
import type { LibraryTab, ReaderTheme, StoredDocumentMeta } from '../types';

interface LibraryViewProps {
  documents: StoredDocumentMeta[];
  loadingFile: boolean;
  errorMessage: string | null;
  onClearError: () => void;
  theme: ReaderTheme;
  onChangeTheme: (theme: ReaderTheme) => void;
  onPickFile: () => void;
  onDropFiles: (files: FileList | File[]) => void;
  onOpenStoredDoc: (id: string) => void;
  onToggleFavorite: (id: string) => void;
  onDeleteStoredDoc: (id: string) => void;
  onOpenSample: (sample: SampleDocDescriptor) => void;
  onDownloadSample: (sample: SampleDocDescriptor) => void;
}

export function LibraryView({
  documents,
  loadingFile,
  errorMessage,
  onClearError,
  theme,
  onChangeTheme,
  onPickFile,
  onDropFiles,
  onOpenStoredDoc,
  onToggleFavorite,
  onDeleteStoredDoc,
  onOpenSample,
  onDownloadSample,
}: LibraryViewProps) {
  const [activeTab, setActiveTab] = useState<LibraryTab>('recent');
  const [searchQuery, setSearchQuery] = useState('');
  const [dropActive, setDropActive] = useState(false);

  const favoriteCount = useMemo(
    () => documents.filter((d) => d.favorite).length,
    [documents]
  );

  const filteredDocuments = useMemo(() => {
    const base =
      activeTab === 'favorites'
        ? documents.filter((d) => d.favorite)
        : documents;

    const q = searchQuery.trim().toLowerCase();
    if (!q) return base;
    return base.filter(
      (doc) =>
        doc.name.toLowerCase().includes(q) ||
        doc.previewText.toLowerCase().includes(q)
    );
  }, [documents, activeTab, searchQuery]);

  const scrollToLibrary = (tab: LibraryTab) => {
    setActiveTab(tab);
    const el = document.getElementById('library-workspace');
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  };

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 transition-colors">
      {/* Strict 3-Zone Top Bar Contract */}
      <header className="sticky top-0 z-30 bg-white/95 dark:bg-slate-950/95 backdrop-blur-md border-b border-slate-200 dark:border-slate-800">
        <div className="max-w-6xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between gap-8">
          {/* Zone 1: Single text element wordmark */}
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              window.scrollTo({ top: 0, behavior: 'smooth' });
            }}
            className="text-lg font-bold tracking-tight text-slate-900 dark:text-white whitespace-nowrap shrink-0"
          >
            OsonDoc
          </a>

          {/* Zone 2: Clean single-line text nav links */}
          <nav
            aria-label="Asosiy bo'limlar"
            className="hidden md:flex items-center gap-7 text-sm font-medium text-slate-600 dark:text-slate-400"
          >
            <button
              type="button"
              onClick={() => scrollToLibrary('recent')}
              className={`py-1 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'recent'
                  ? 'border-blue-700 dark:border-blue-400 text-slate-900 dark:text-white'
                  : 'border-transparent hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              Fayllarim
            </button>
            <button
              type="button"
              onClick={() => scrollToLibrary('favorites')}
              className={`py-1 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'favorites'
                  ? 'border-blue-700 dark:border-blue-400 text-slate-900 dark:text-white'
                  : 'border-transparent hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              Saqlanganlar
            </button>
            <button
              type="button"
              onClick={() => scrollToLibrary('samples')}
              className={`py-1 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'samples'
                  ? 'border-blue-700 dark:border-blue-400 text-slate-900 dark:text-white'
                  : 'border-transparent hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              Namunalar
            </button>
            <a
              href="#afzalliklar"
              className="py-1 border-b-2 border-transparent hover:text-slate-900 dark:hover:text-white transition-colors whitespace-nowrap shrink-0"
            >
              Imkoniyatlar
            </a>
          </nav>

          {/* Zone 3: 1 Primary Action */}
          <div className="shrink-0">
            <button
              type="button"
              onClick={onPickFile}
              className="h-10 px-4 rounded-lg bg-blue-700 hover:bg-blue-800 active:scale-[0.98] text-white text-sm font-medium inline-flex items-center gap-2 transition-all whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FolderOpen className="w-4 h-4" />
              <span>Fayl ochish</span>
            </button>
          </div>
        </div>
      </header>

      <main
        id="top"
        className="flex-1 w-full max-w-6xl mx-auto px-4 sm:px-6 lg:px-8 pt-8 sm:pt-12 pb-24 md:pb-20"
      >
        {/* Error Alert Banner */}
        {errorMessage && (
          <div
            role="alert"
            className="mb-8 rounded-xl border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 px-4 py-3.5 flex items-start justify-between gap-3 text-red-800 dark:text-red-200"
          >
            <div className="flex items-start gap-3">
              <AlertCircle className="w-5 h-5 shrink-0 mt-0.5 text-red-600 dark:text-red-400" />
              <p className="text-sm leading-relaxed">{errorMessage}</p>
            </div>
            <button
              type="button"
              onClick={onClearError}
              aria-label="Xabarni yopish"
              className="p-1 rounded-md hover:bg-red-100 dark:hover:bg-red-900/40 shrink-0"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* Hero Split: Dominant Dropzone Focal Anchor + Clean Capabilities Summary */}
        <section className="grid grid-cols-1 lg:grid-cols-12 gap-8 items-stretch mb-14">
          {/* Left 7 cols: Headline + Interactive DOCX Dropzone */}
          <div className="lg:col-span-7 flex flex-col justify-between gap-6">
            <div>
              <h1
                className="text-3xl sm:text-4xl lg:text-[42px] font-bold tracking-tight text-slate-900 dark:text-white leading-[1.15]"
                style={{ textWrap: 'balance' }}
              >
                Word fayllarini reklamasiz, bir zumda oching.
              </h1>
              <p className="mt-3.5 text-base text-slate-600 dark:text-slate-400 leading-relaxed max-w-xl">
                Reklamalar, kutish oynalari va ro&apos;yxatdan o&apos;tishlarsiz. Barcha{' '}
                <span className="font-mono text-slate-800 dark:text-slate-200">.docx</span>{' '}
                hujjatlar to&apos;g&apos;ridan-to&apos;g&apos;ri qurilmangizda ochiladi va hech qayerga yuklanmaydi.
              </p>
            </div>

            {/* Interactive File Dropzone */}
            <div
              role="button"
              tabIndex={0}
              onClick={onPickFile}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  onPickFile();
                }
              }}
              onDragOver={(e) => {
                e.preventDefault();
                setDropActive(true);
              }}
              onDragLeave={() => setDropActive(false)}
              onDrop={(e) => {
                e.preventDefault();
                setDropActive(false);
                if (e.dataTransfer.files?.length) {
                  onDropFiles(e.dataTransfer.files);
                }
              }}
              className={`group rounded-2xl border-2 border-dashed p-7 sm:p-9 transition-all cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-blue-600 ${
                dropActive
                  ? 'border-blue-600 bg-blue-50/70 dark:bg-blue-950/40'
                  : 'border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 hover:border-blue-500 dark:hover:border-blue-500'
              }`}
            >
              <div className="flex flex-col sm:flex-row sm:items-center gap-5">
                <div className="w-14 h-14 rounded-xl bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-400 flex items-center justify-center shrink-0 transition-transform group-hover:scale-105">
                  {loadingFile ? (
                    <Loader2 className="w-6 h-6 animate-spin" />
                  ) : (
                    <Upload className="w-6 h-6" />
                  )}
                </div>

                <div className="flex-1 min-w-0">
                  <p className="text-base font-semibold text-slate-900 dark:text-white">
                    {loadingFile
                      ? 'Hujjat tayyorlanmoqda...'
                      : 'Word (.docx) faylini tanlang yoki shu yerga tashlang'}
                  </p>
                  <p className="mt-1 text-sm text-slate-500 dark:text-slate-400">
                    Telefon va kompyuterdan istalgan .docx hujjatni darhol o&apos;qing
                  </p>
                </div>

                <span className="inline-flex items-center justify-center h-11 px-5 rounded-xl bg-slate-900 dark:bg-white text-white dark:text-slate-900 text-sm font-medium shrink-0 whitespace-nowrap group-hover:bg-blue-700 dark:group-hover:bg-blue-100 transition-colors">
                  Tanlash
                </span>
              </div>
            </div>
          </div>

          {/* Right 5 cols: Editorial Value Panel + Theme Selector */}
          <div
            id="afzalliklar"
            className="lg:col-span-5 rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6 sm:p-7 flex flex-col justify-between gap-6"
          >
            <div className="space-y-5">
              <div className="flex items-center justify-between gap-3 pb-4 border-b border-slate-100 dark:border-slate-800">
                <h2 className="text-sm font-semibold text-slate-900 dark:text-white">
                  Nima uchun OsonDoc qulay?
                </h2>
                <button
                  type="button"
                  onClick={() =>
                    onChangeTheme(theme === 'dark' ? 'light' : 'dark')
                  }
                  aria-label="Yorug' yoki tungi mavzu"
                  className="h-9 px-3 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 inline-flex items-center gap-1.5 transition-colors whitespace-nowrap"
                >
                  {theme === 'dark' ? (
                    <>
                      <Sun className="w-3.5 h-3.5" />
                      <span>Yorug&apos;</span>
                    </>
                  ) : (
                    <>
                      <Moon className="w-3.5 h-3.5" />
                      <span>Tungi</span>
                    </>
                  )}
                </button>
              </div>

              <div className="space-y-4">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900 dark:text-white">
                    01. Mutlaqo reklamasiz va maxfiy
                  </h3>
                  <p className="mt-1 text-sm text-slate-600 dark:text-slate-400 leading-relaxed">
                    Hujjatlaringiz serverga yuborilmaydi — barchasi brauzer ichida ochiladi va o&apos;zingizda saqlanadi.
                  </p>
                </div>

                <div>
                  <h3 className="text-sm font-semibold text-slate-900 dark:text-white">
                    02. Ikki xil qulay o&apos;qish rejimi
                  </h3>
                  <p className="mt-1 text-sm text-slate-600 dark:text-slate-400 leading-relaxed">
                    Telefonda ko&apos;z charchamasligi uchun moslashuvchan o&apos;qish rejimi hamda Word&apos;ning asl sahifa ko&apos;rinishi.
                  </p>
                </div>

                <div>
                  <h3 className="text-sm font-semibold text-slate-900 dark:text-white">
                    03. Tezkor qidiruv, mundarija va PDF
                  </h3>
                  <p className="mt-1 text-sm text-slate-600 dark:text-slate-400 leading-relaxed">
                    Katta shartnoma yoki kurs ishlaridan kerakli so&apos;zni darhol toping, matnni nusxalang yoki PDF qilib saqlang.
                  </p>
                </div>
              </div>
            </div>

            <div className="pt-4 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between text-xs text-slate-500 dark:text-slate-400 font-mono tabular-nums">
              <span>Saqlangan tarix: {documents.length} ta fayl</span>
              <span>DOCX · 100% oflayn</span>
            </div>
          </div>
        </section>

        {/* Library Workspace Section */}
        <section id="library-workspace" className="scroll-mt-20">
          {/* Toolbar: Segmented Tabs + Search Input */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-5">
            <div
              role="tablist"
              aria-label="Hujjatlar ro'yxati"
              className="inline-flex items-center p-1 rounded-xl bg-slate-200/70 dark:bg-slate-900 border border-slate-200 dark:border-slate-800 self-start"
            >
              <button
                type="button"
                role="tab"
                aria-selected={activeTab === 'recent'}
                onClick={() => setActiveTab('recent')}
                className={`px-3.5 py-2 rounded-lg text-xs sm:text-sm font-medium transition-colors whitespace-nowrap ${
                  activeTab === 'recent'
                    ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-xs'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                So&apos;nggi fayllar ({documents.length})
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={activeTab === 'favorites'}
                onClick={() => setActiveTab('favorites')}
                className={`px-3.5 py-2 rounded-lg text-xs sm:text-sm font-medium transition-colors whitespace-nowrap ${
                  activeTab === 'favorites'
                    ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-xs'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                Saqlanganlar ({favoriteCount})
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={activeTab === 'samples'}
                onClick={() => setActiveTab('samples')}
                className={`px-3.5 py-2 rounded-lg text-xs sm:text-sm font-medium transition-colors whitespace-nowrap ${
                  activeTab === 'samples'
                    ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-xs'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                Namunalar ({SAMPLE_DOCUMENTS.length})
              </button>
            </div>

            {activeTab !== 'samples' && documents.length > 0 && (
              <div className="relative w-full sm:w-72">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Fayllar ichidan qidirish..."
                  className="w-full h-10 pl-9 pr-8 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-sm text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600/25 focus:border-blue-600"
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => setSearchQuery('')}
                    aria-label="Tozalash"
                    className="absolute right-2 top-1/2 -translate-y-1/2 p-1 text-slate-400 hover:text-slate-600"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
            )}
          </div>

          {/* Tab Panel: Recent & Favorites */}
          {activeTab !== 'samples' ? (
            filteredDocuments.length > 0 ? (
              <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 divide-y divide-slate-100 dark:divide-slate-800 overflow-hidden">
                {filteredDocuments.map((doc) => (
                  <div
                    key={doc.id}
                    role="button"
                    tabIndex={0}
                    onClick={() => onOpenStoredDoc(doc.id)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === ' ') {
                        e.preventDefault();
                        onOpenStoredDoc(doc.id);
                      }
                    }}
                    className="group flex items-center gap-4 px-4 sm:px-6 py-4 hover:bg-slate-50 dark:hover:bg-slate-800/60 transition-colors cursor-pointer"
                  >
                    <div className="w-10 h-10 rounded-xl bg-blue-50 dark:bg-blue-950/60 text-blue-700 dark:text-blue-400 flex items-center justify-center shrink-0">
                      <FileText className="w-5 h-5" />
                    </div>

                    <div className="flex-1 min-w-0">
                      <h3 className="text-sm sm:text-base font-semibold text-slate-900 dark:text-white truncate group-hover:text-blue-700 dark:group-hover:text-blue-400 transition-colors">
                        {doc.name}
                      </h3>
                      {doc.previewText && (
                        <p className="mt-0.5 text-xs sm:text-sm text-slate-500 dark:text-slate-400 truncate">
                          {doc.previewText}
                        </p>
                      )}
                      <div className="mt-1.5 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs font-mono tabular-nums text-slate-500 dark:text-slate-400">
                        <span>{formatFileSize(doc.size)}</span>
                        <span aria-hidden="true">·</span>
                        <span>{formatNumber(doc.wordCount)} so&apos;z</span>
                        <span aria-hidden="true">·</span>
                        <span>{doc.readingMinutes} daq</span>
                        <span aria-hidden="true">·</span>
                        <span>{formatRelativeDate(doc.openedAt)}</span>
                      </div>
                    </div>

                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          onToggleFavorite(doc.id);
                        }}
                        aria-label={
                          doc.favorite
                            ? "Saqlanganlardan olish"
                            : "Saqlanganlarga qo'shish"
                        }
                        className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded-lg text-slate-400 hover:text-amber-500 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
                      >
                        <Star
                          className={`w-4 h-4 ${
                            doc.favorite
                              ? 'fill-amber-400 text-amber-500'
                              : ''
                          }`}
                        />
                      </button>
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          onDeleteStoredDoc(doc.id);
                        }}
                        aria-label="Ro'yxatdan o'chirish"
                        className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded-lg text-slate-400 hover:text-red-600 dark:hover:text-red-400 hover:bg-red-50 dark:hover:bg-red-950/40 transition-colors"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 px-6 py-14 text-center">
                <div className="w-12 h-12 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-500 dark:text-slate-400 flex items-center justify-center mx-auto mb-4">
                  <BookOpen className="w-6 h-6" />
                </div>
                <h3 className="text-base font-semibold text-slate-900 dark:text-white">
                  {searchQuery.trim()
                    ? "Qidiruv bo'yicha fayl topilmadi"
                    : activeTab === 'favorites'
                      ? "Hali saqlangan fayllar yo'q"
                      : "Hali hech qanday hujjat ochilmagan"}
                </h3>
                <p className="mt-1.5 text-sm text-slate-500 dark:text-slate-400 max-w-md mx-auto">
                  {searchQuery.trim()
                    ? "Boshqa kalit so'z bilan izlab ko'ring yoki qidiruvni tozalang."
                    : activeTab === 'favorites'
                      ? "Muhim hujjatlarni tez topish uchun yulduzcha belgisini bosib saqlab qo'ying."
                      : "Ochilgan Word (.docx) fayllaringiz keyinroq oflayn ochish uchun shu yerda qulay tartibda saqlanadi."}
                </p>
                {!searchQuery.trim() && (
                  <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
                    <button
                      type="button"
                      onClick={onPickFile}
                      className="h-10 px-4 rounded-xl bg-blue-700 hover:bg-blue-800 text-white text-sm font-medium inline-flex items-center gap-2 transition-colors"
                    >
                      <FolderOpen className="w-4 h-4" />
                      <span>Fayl tanlash</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setActiveTab('samples')}
                      className="h-10 px-4 rounded-xl border border-slate-200 dark:border-slate-700 text-sm font-medium text-slate-700 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors"
                    >
                      Tayyor namunalarni ko&apos;rish
                    </button>
                  </div>
                )}
              </div>
            )
          ) : null}

          {/* Always showcase Sample Documents when on Samples tab OR below empty recent state for instant first-use testing */}
          {(activeTab === 'samples' ||
            (activeTab === 'recent' && documents.length === 0)) && (
            <div className={activeTab === 'recent' ? 'mt-12' : ''}>
              {activeTab === 'recent' && (
                <div className="flex items-baseline justify-between mb-4">
                  <div>
                    <h2 className="text-lg font-semibold text-slate-900 dark:text-white">
                      Hoziroq sinab ko&apos;ring
                    </h2>
                    <p className="text-sm text-slate-500 dark:text-slate-400 mt-0.5">
                      Haqiqiy .docx formatdagi tayyor o&apos;zbekcha namunalar
                    </p>
                  </div>
                </div>
              )}

              <div className="grid grid-cols-1 md:grid-cols-3 gap-5">
                {SAMPLE_DOCUMENTS.map((sample) => (
                  <div
                    key={sample.id}
                    className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-5 flex flex-col justify-between gap-5 hover:border-slate-300 dark:hover:border-slate-700 transition-colors"
                  >
                    <div>
                      <div className="text-xs font-medium text-blue-700 dark:text-blue-400">
                        {sample.category}
                      </div>
                      <h3 className="mt-1.5 text-base font-semibold text-slate-900 dark:text-white leading-snug">
                        {sample.title}
                      </h3>
                      <p className="mt-2 text-sm text-slate-600 dark:text-slate-400 leading-relaxed">
                        {sample.description}
                      </p>
                    </div>

                    <div className="pt-4 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between gap-3">
                      <span className="text-xs font-mono tabular-nums text-slate-500 dark:text-slate-400">
                        DOCX · {sample.pagesHint}
                      </span>

                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => onDownloadSample(sample)}
                          title="DOCX faylni yuklab olish"
                          aria-label={`${sample.title} faylini yuklab olish`}
                          className="h-9 w-9 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 inline-flex items-center justify-center transition-colors"
                        >
                          <Download className="w-4 h-4" />
                        </button>
                        <button
                          type="button"
                          onClick={() => onOpenSample(sample)}
                          className="h-9 px-3.5 rounded-lg bg-slate-900 dark:bg-white text-white dark:text-slate-900 text-xs font-medium hover:bg-blue-700 dark:hover:bg-blue-100 transition-colors whitespace-nowrap"
                        >
                          Ochish
                        </button>
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </section>
      </main>

      {/* Quiet Footer */}
      <footer className="hidden md:block border-t border-slate-200 dark:border-slate-800 py-6">
        <div className="max-w-6xl mx-auto px-4 sm:px-6 lg:px-8 flex items-center justify-between text-xs text-slate-500 dark:text-slate-400">
          <span>OsonDoc — Word (.docx) hujjatlarini reklamasiz o&apos;qish</span>
          <span>Barcha fayllar faqat sizning qurilmangizda qayta ishlanadi</span>
        </div>
      </footer>

      {/* Mobile Bottom Navigation Bar */}
      <nav
        aria-label="Mobil navigatsiya"
        className="md:hidden fixed bottom-0 left-0 right-0 z-30 bg-white/95 dark:bg-slate-950/95 backdrop-blur-md border-t border-slate-200 dark:border-slate-800"
      >
        <div className="grid grid-cols-3 h-14">
          <button
            type="button"
            onClick={() => setActiveTab('recent')}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium ${
              activeTab === 'recent'
                ? 'text-blue-700 dark:text-blue-400'
                : 'text-slate-500 dark:text-slate-400'
            }`}
          >
            <FileText className="w-5 h-5" />
            <span>Fayllarim</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('favorites')}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium ${
              activeTab === 'favorites'
                ? 'text-blue-700 dark:text-blue-400'
                : 'text-slate-500 dark:text-slate-400'
            }`}
          >
            <Star className="w-5 h-5" />
            <span>Saqlanganlar</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('samples')}
            className={`flex flex-col items-center justify-center gap-0.5 text-[11px] font-medium ${
              activeTab === 'samples'
                ? 'text-blue-700 dark:text-blue-400'
                : 'text-slate-500 dark:text-slate-400'
            }`}
          >
            <BookOpen className="w-5 h-5" />
            <span>Namunalar</span>
          </button>
        </div>
      </nav>
    </div>
  );
}
