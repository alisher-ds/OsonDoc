import { Upload } from 'lucide-react';
import { useCallback, useEffect, useRef, useState } from 'react';
import { DocumentReader } from './components/DocumentReader';
import { LibraryView } from './components/LibraryView';
import { parseDocx } from './lib/docxEngine';
import {
  generateSampleDocxBuffer,
  type SampleDocDescriptor,
} from './lib/sampleDocx';
import {
  deleteStoredDocument,
  getStoredDocument,
  listStoredDocuments,
  loadPreferences,
  savePreferences,
  saveStoredDocument,
  toggleFavoriteDocument,
  touchDocumentOpenedAt,
} from './lib/storage';
import type {
  ParsedDoc,
  ReaderPreferences,
  ReaderTheme,
  StoredDocumentMeta,
} from './types';

interface ActiveDocumentState {
  id: string;
  name: string;
  size: number;
  favorite: boolean;
  buffer: ArrayBuffer;
  parsed: ParsedDoc;
}

export default function App() {
  const [prefs, setPrefs] = useState<ReaderPreferences>(() => loadPreferences());
  const [documents, setDocuments] = useState<StoredDocumentMeta[]>([]);
  const [activeDoc, setActiveDoc] = useState<ActiveDocumentState | null>(null);
  const [loadingFile, setLoadingFile] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);
  const [globalDragOver, setGlobalDragOver] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const dragCounterRef = useRef(0);
  const toastTimeoutRef = useRef<number | null>(null);

  const showToast = useCallback((message: string) => {
    setToast(message);
    if (toastTimeoutRef.current) {
      window.clearTimeout(toastTimeoutRef.current);
    }
    toastTimeoutRef.current = window.setTimeout(() => {
      setToast(null);
    }, 2600);
  }, []);

  // Sync .dark class on <html> cleanly whenever theme changes
  useEffect(() => {
    const root = document.documentElement;
    if (prefs.theme === 'dark') {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
    savePreferences(prefs);
  }, [prefs]);

  const refreshLibrary = useCallback(async () => {
    const list = await listStoredDocuments();
    setDocuments(list);
  }, []);

  useEffect(() => {
    refreshLibrary();
  }, [refreshLibrary]);

  const handleUpdatePrefs = useCallback((patch: Partial<ReaderPreferences>) => {
    setPrefs((prev) => ({ ...prev, ...patch }));
  }, []);

  const openArrayBuffer = useCallback(
    async (buffer: ArrayBuffer, fileName: string, persist = true) => {
      setLoadingFile(true);
      setErrorMessage(null);
      try {
        const parsed = await parseDocx(buffer, fileName);

        let id = `mem_${Date.now()}`;
        let favorite = false;

        if (persist) {
          try {
            const savedMeta = await saveStoredDocument({
              name: fileName,
              size: buffer.byteLength,
              openedAt: Date.now(),
              wordCount: parsed.wordCount,
              readingMinutes: parsed.readingMinutes,
              previewText: parsed.previewText,
              data: buffer,
            });
            id = savedMeta.id;
            favorite = savedMeta.favorite;
            await refreshLibrary();
          } catch {
            // Even if IndexedDB is blocked in private mode, still open the file seamlessly
          }
        }

        setActiveDoc({
          id,
          name: fileName,
          size: buffer.byteLength,
          favorite,
          buffer: buffer.slice(0),
          parsed,
        });
        window.scrollTo({ top: 0, behavior: 'instant' as ScrollBehavior });
      } catch (err) {
        const msg =
          err instanceof Error
            ? err.message
            : "Faylni ochishda kutilmagan xatolik yuz berdi.";
        setErrorMessage(msg);
        showToast(msg);
      } finally {
        setLoadingFile(false);
      }
    },
    [refreshLibrary, showToast]
  );

  const handleFilesSelected = useCallback(
    async (files: FileList | File[]) => {
      const list = Array.from(files);
      if (list.length === 0) return;
      const file = list[0];
      try {
        const buffer = await file.arrayBuffer();
        await openArrayBuffer(buffer, file.name, true);
      } catch {
        setErrorMessage("Faylni o'qib bo'lmadi. Qayta urinib ko'ring.");
      }
    },
    [openArrayBuffer]
  );

  // Global window drag-and-drop so users can drop a .docx anywhere anytime
  useEffect(() => {
    const onDragEnter = (e: DragEvent) => {
      if (!e.dataTransfer?.types?.includes('Files')) return;
      e.preventDefault();
      dragCounterRef.current += 1;
      setGlobalDragOver(true);
    };
    const onDragOver = (e: DragEvent) => {
      if (!e.dataTransfer?.types?.includes('Files')) return;
      e.preventDefault();
    };
    const onDragLeave = (e: DragEvent) => {
      if (!e.dataTransfer?.types?.includes('Files')) return;
      e.preventDefault();
      dragCounterRef.current = Math.max(0, dragCounterRef.current - 1);
      if (dragCounterRef.current === 0) {
        setGlobalDragOver(false);
      }
    };
    const onDrop = (e: DragEvent) => {
      e.preventDefault();
      dragCounterRef.current = 0;
      setGlobalDragOver(false);
      if (e.dataTransfer?.files?.length) {
        handleFilesSelected(e.dataTransfer.files);
      }
    };

    window.addEventListener('dragenter', onDragEnter);
    window.addEventListener('dragover', onDragOver);
    window.addEventListener('dragleave', onDragLeave);
    window.addEventListener('drop', onDrop);
    return () => {
      window.removeEventListener('dragenter', onDragEnter);
      window.removeEventListener('dragover', onDragOver);
      window.removeEventListener('dragleave', onDragLeave);
      window.removeEventListener('drop', onDrop);
    };
  }, [handleFilesSelected]);

  const handleOpenStoredDoc = useCallback(
    async (id: string) => {
      setLoadingFile(true);
      setErrorMessage(null);
      try {
        const record = await getStoredDocument(id);
        if (!record) {
          setErrorMessage("Bu hujjat qurilma xotirasida topilmadi.");
          await refreshLibrary();
          return;
        }
        const parsed = await parseDocx(record.data, record.name);
        await touchDocumentOpenedAt(id);
        await refreshLibrary();
        setActiveDoc({
          id: record.id,
          name: record.name,
          size: record.size,
          favorite: record.favorite,
          buffer: record.data.slice(0),
          parsed,
        });
        window.scrollTo({ top: 0, behavior: 'instant' as ScrollBehavior });
      } catch {
        setErrorMessage("Saqlangan hujjatni ochishda xatolik yuz berdi.");
      } finally {
        setLoadingFile(false);
      }
    },
    [refreshLibrary]
  );

  const handleToggleFavorite = useCallback(
    async (id: string) => {
      const nextFav = await toggleFavoriteDocument(id);
      await refreshLibrary();
      setActiveDoc((prev) =>
        prev && prev.id === id ? { ...prev, favorite: nextFav } : prev
      );
      showToast(
        nextFav ? "Saqlanganlarga qo'shildi" : "Saqlanganlardan olib tashlandi"
      );
    },
    [refreshLibrary, showToast]
  );

  const handleDeleteStoredDoc = useCallback(
    async (id: string) => {
      await deleteStoredDocument(id);
      await refreshLibrary();
      showToast("Fayl ro'yxatdan o'chirildi");
    },
    [refreshLibrary, showToast]
  );

  const handleOpenSample = useCallback(
    async (sample: SampleDocDescriptor) => {
      setLoadingFile(true);
      try {
        const buffer = await generateSampleDocxBuffer(sample.id);
        await openArrayBuffer(buffer, sample.fileName, true);
      } catch {
        setErrorMessage("Namuna hujjatini yaratishda xatolik yuz berdi.");
        setLoadingFile(false);
      }
    },
    [openArrayBuffer]
  );

  const handleDownloadSample = useCallback(
    async (sample: SampleDocDescriptor) => {
      try {
        const buffer = await generateSampleDocxBuffer(sample.id);
        const blob = new Blob([buffer], {
          type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = sample.fileName;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        showToast(`${sample.fileName} yuklab olindi`);
      } catch {
        showToast("Namuna faylini yuklab bo'lmadi");
      }
    },
    [showToast]
  );

  const triggerFilePicker = useCallback(() => {
    fileInputRef.current?.click();
  }, []);

  return (
    <>
      {/* Hidden native file picker supporting .docx */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        className="hidden"
        onChange={(e) => {
          if (e.target.files?.length) {
            handleFilesSelected(e.target.files);
            e.target.value = '';
          }
        }}
      />

      {activeDoc ? (
        <DocumentReader
          docId={activeDoc.id}
          fileName={activeDoc.name}
          fileSize={activeDoc.size}
          favorite={activeDoc.favorite}
          buffer={activeDoc.buffer}
          parsed={activeDoc.parsed}
          prefs={prefs}
          onUpdatePrefs={handleUpdatePrefs}
          onToggleFavorite={() => handleToggleFavorite(activeDoc.id)}
          onClose={() => setActiveDoc(null)}
          onOpenAnotherFile={triggerFilePicker}
          onToast={showToast}
        />
      ) : (
        <LibraryView
          documents={documents}
          loadingFile={loadingFile}
          errorMessage={errorMessage}
          onClearError={() => setErrorMessage(null)}
          theme={prefs.theme}
          onChangeTheme={(theme: ReaderTheme) => handleUpdatePrefs({ theme })}
          onPickFile={triggerFilePicker}
          onDropFiles={handleFilesSelected}
          onOpenStoredDoc={handleOpenStoredDoc}
          onToggleFavorite={handleToggleFavorite}
          onDeleteStoredDoc={handleDeleteStoredDoc}
          onOpenSample={handleOpenSample}
          onDownloadSample={handleDownloadSample}
        />
      )}

      {/* Full-viewport Drag & Drop Overlay */}
      {globalDragOver && (
        <div className="no-print fixed inset-0 z-50 bg-slate-950/55 backdrop-blur-xs flex items-center justify-center p-6 pointer-events-none">
          <div className="w-full max-w-md rounded-2xl border-2 border-dashed border-blue-400 bg-white dark:bg-slate-900 p-10 text-center shadow-2xl">
            <div className="w-14 h-14 rounded-2xl bg-blue-50 dark:bg-blue-950/70 text-blue-700 dark:text-blue-400 flex items-center justify-center mx-auto mb-4">
              <Upload className="w-7 h-7" />
            </div>
            <p className="text-lg font-semibold text-slate-900 dark:text-white">
              Word (.docx) faylini shu yerga qo&apos;ying
            </p>
            <p className="mt-1.5 text-sm text-slate-500 dark:text-slate-400">
              Hujjat reklamasiz va darhol ochiladi
            </p>
          </div>
        </div>
      )}

      {/* Subtle Toast Notification */}
      {toast && (
        <div
          role="status"
          aria-live="polite"
          className="no-print fixed bottom-20 md:bottom-6 left-1/2 -translate-x-1/2 z-50 px-4 py-2.5 rounded-xl bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-sm font-medium shadow-lg whitespace-nowrap"
        >
          {toast}
        </div>
      )}
    </>
  );
}
