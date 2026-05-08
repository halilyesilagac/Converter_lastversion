/*
 * Ana Sayfa (Frontend)
 *
 * Bu ekranda kullanicidan dosyalari aliyorum ve backend'e gonderiyorum.
 * Ayrica iki farkli calisma modunu buradan secilebilecek hale getirdim:
 * - Normal mod: Her belge tek PDF
 * - Parcalara bol modu: Her PDF sayfa sayfa 1.pdf, 2.pdf... diye ZIP'e girer
 */

'use client';

import { useRef, useState, useEffect } from 'react';

type OutputType = 'toPdf' | 'toXls' | 'toJpg';
type ThemeName = 'corporate' | 'forest' | 'sunset';

type ThemePalette = {
  blobA: string;
  blobB: string;
  badge: string;
  accentText: string;
  tabActive: string;
  tabSubActive: string;
  dropZone: string;
  dropOverlay: string;
  splitBox: string;
  splitHeading: string;
  splitText: string;
  splitInput: string;
  cta: string;
  progress: string;
  progressFill: string;
  selectorActive: string;
};

type ConversionHistoryItem = {
  id: string;
  outputType: OutputType;
  fileCount: number;
  fileNames: string[];
  splitPages: boolean;
  timestamp: string;
};

const THEME_LABELS: Record<ThemeName, string> = {
  corporate: 'Corporate',
  forest: 'Forest',
  sunset: 'Sunset',
};

const THEME_STYLES: Record<ThemeName, ThemePalette> = {
  corporate: {
    blobA: 'bg-blue-400/20',
    blobB: 'bg-indigo-400/20',
    badge: 'border-blue-900/20 bg-blue-900/5 text-blue-950',
    accentText: 'text-blue-800',
    tabActive: 'bg-slate-800 text-white shadow-lg shadow-slate-900/20',
    tabSubActive: 'text-slate-200',
    dropZone: 'border-blue-800/35 bg-blue-50/70 hover:border-blue-800 hover:bg-blue-50',
    dropOverlay:
      'bg-[radial-gradient(circle_at_85%_20%,rgba(30,64,175,0.16),transparent_35%),radial-gradient(circle_at_20%_80%,rgba(30,41,59,0.12),transparent_30%)]',
    splitBox: 'border-blue-200 bg-blue-50/80',
    splitHeading: 'text-blue-900',
    splitText: 'text-blue-800',
    splitInput: 'accent-blue-700',
    cta: 'bg-gradient-to-r from-slate-800 to-blue-700 text-white shadow-lg shadow-slate-900/20 hover:-translate-y-0.5 hover:from-slate-900 hover:to-blue-800',
    progress: 'border-blue-700/30 bg-blue-50 text-blue-900',
    progressFill: 'bg-gradient-to-r from-blue-700 via-blue-600 to-cyan-500',
    selectorActive: 'bg-slate-800 text-white',
  },
  forest: {
    blobA: 'bg-emerald-400/20',
    blobB: 'bg-lime-300/20',
    badge: 'border-emerald-900/20 bg-emerald-900/5 text-emerald-950',
    accentText: 'text-emerald-800',
    tabActive: 'bg-emerald-800 text-white shadow-lg shadow-emerald-900/20',
    tabSubActive: 'text-emerald-100',
    dropZone: 'border-emerald-800/35 bg-emerald-50/70 hover:border-emerald-800 hover:bg-emerald-50',
    dropOverlay:
      'bg-[radial-gradient(circle_at_85%_20%,rgba(6,95,70,0.16),transparent_35%),radial-gradient(circle_at_20%_80%,rgba(54,83,20,0.12),transparent_30%)]',
    splitBox: 'border-emerald-200 bg-emerald-50/80',
    splitHeading: 'text-emerald-900',
    splitText: 'text-emerald-800',
    splitInput: 'accent-emerald-700',
    cta: 'bg-gradient-to-r from-emerald-800 to-teal-700 text-white shadow-lg shadow-emerald-900/20 hover:-translate-y-0.5 hover:from-emerald-900 hover:to-teal-800',
    progress: 'border-emerald-700/30 bg-emerald-50 text-emerald-900',
    progressFill: 'bg-gradient-to-r from-emerald-700 via-teal-600 to-lime-500',
    selectorActive: 'bg-emerald-800 text-white',
  },
  sunset: {
    blobA: 'bg-amber-300/25',
    blobB: 'bg-rose-300/20',
    badge: 'border-orange-900/20 bg-orange-900/5 text-orange-950',
    accentText: 'text-orange-800',
    tabActive: 'bg-orange-800 text-white shadow-lg shadow-orange-900/20',
    tabSubActive: 'text-orange-100',
    dropZone: 'border-orange-800/35 bg-orange-50/70 hover:border-orange-800 hover:bg-orange-50',
    dropOverlay:
      'bg-[radial-gradient(circle_at_85%_20%,rgba(194,65,12,0.16),transparent_35%),radial-gradient(circle_at_20%_80%,rgba(190,24,93,0.12),transparent_30%)]',
    splitBox: 'border-orange-200 bg-orange-50/80',
    splitHeading: 'text-orange-900',
    splitText: 'text-orange-800',
    splitInput: 'accent-orange-700',
    cta: 'bg-gradient-to-r from-orange-800 to-rose-700 text-white shadow-lg shadow-orange-900/20 hover:-translate-y-0.5 hover:from-orange-900 hover:to-rose-800',
    progress: 'border-orange-700/30 bg-orange-50 text-orange-900',
    progressFill: 'bg-gradient-to-r from-orange-700 via-rose-600 to-amber-500',
    selectorActive: 'bg-orange-800 text-white',
  },
};

const MODE_DESCRIPTIONS: Record<OutputType, string> = {
  toPdf: 'Ofis dosyalarini ve gorselleri standart PDF akisina cevirir.',
  toXls: 'Tablo agirlikli JSON/CSV/HTML verisini analiz edilebilir XLSX raporuna donusturur.',
  toJpg: 'Belge icerigini sunum ve raporlar icin gorsele aktarir.',
};

const MODE_SUPPORTS: Record<OutputType, string> = {
  toPdf: 'PDF, DOC, DOCX, JPG, PNG, XLS, XLSX, PPT, PPTX',
  toXls: 'JSON, CSV, HTML TABLE',
  toJpg: 'PDF, DOC, DOCX, XLS, XLSX, PPT, PPTX',
};

const INPUT_ACCEPTS: Record<OutputType, string> = {
  toPdf: '.pdf,.doc,.docx,.jpg,.jpeg,.png,.xls,.xlsx,.ppt,.pptx',
  toXls: '.json,.csv,.html,.htm',
  toJpg: '.pdf,.doc,.docx,.xls,.xlsx,.ppt,.pptx',
};

const CTA_LABELS: Record<OutputType, string> = {
  toPdf: "PDF'e Dönüştür",
  toXls: "XLS'e Dönüştür",
  toJpg: "JPG'ye Dönüştür",
};

export default function Home() {
  const [files, setFiles] = useState<File[]>([]);
  const [converting, setConverting] = useState(false);
  const [progress, setProgress] = useState('');
  const [progressPercent, setProgressPercent] = useState(0);
  const [splitPages, setSplitPages] = useState(false);
  const [outputType, setOutputType] = useState<OutputType>('toPdf');
  const [theme, setTheme] = useState<ThemeName>('corporate');
  const [lang, setLang] = useState<'tr' | 'en'>('tr');
  const [dict, setDict] = useState<any>(null);
  const [visitorCount, setVisitorCount] = useState<number | null>(null);
  const [history, setHistory] = useState<ConversionHistoryItem[]>([]);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const currentTheme = THEME_STYLES[theme];

  // Load translations when `lang` changes
  useEffect(() => {
    const loadLang = async () => {
      try {
        const res = await fetch(`/langs/${lang}.json`);
        if (res.ok) {
          const j = await res.json();
          setDict(j);
        }
      } catch (e) {
        // ignore
      }
    };

    loadLang();
  }, [lang]);

  useEffect(() => {
    try {
      const storedHistory = window.localStorage.getItem('document-converter-history');
      if (storedHistory) {
        const parsedHistory = JSON.parse(storedHistory) as ConversionHistoryItem[];
        if (Array.isArray(parsedHistory)) {
          setHistory(
            parsedHistory
              .filter((item) => item && typeof item === 'object')
              .map((item) => ({
                id: typeof item.id === 'string' ? item.id : `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
                outputType: item.outputType === 'toPdf' || item.outputType === 'toXls' || item.outputType === 'toJpg' ? item.outputType : 'toPdf',
                fileCount: Number.isFinite(item.fileCount) ? item.fileCount : 0,
                fileNames: Array.isArray(item.fileNames) ? item.fileNames.filter((name): name is string => typeof name === 'string') : [],
                splitPages: Boolean(item.splitPages),
                timestamp: typeof item.timestamp === 'string' ? item.timestamp : new Date().toISOString(),
              }))
              .slice(0, 5),
          );
        }
      }
    } catch {
      // ignore localStorage errors
    }
  }, []);

  // Increment visitor count once on initial mount only
  useEffect(() => {
    const incVisitor = async () => {
      try {
        const inc = await fetch('/api/visitor', { method: 'POST' });
        if (inc.ok) {
          const j = await inc.json();
          setVisitorCount(Number(j.count || 0));
        }
      } catch (e) {
        // ignore
      }
    };

    incVisitor();
  }, []);

  const ctaLabel = dict?.cta?.[outputType] ?? CTA_LABELS[outputType];
  const heroTitle =
    dict?.heroTitle ?? `${dict?.heroTitleLine1 ?? 'Dosya Dönüşümü'}, ${dict?.heroTitleAccent ?? 'daha düzgün ve daha profesyonel'}`;

  const persistHistory = (nextHistory: ConversionHistoryItem[]) => {
    setHistory(nextHistory);
    try {
      window.localStorage.setItem('document-converter-history', JSON.stringify(nextHistory.slice(0, 5)));
    } catch {
      // ignore localStorage errors
    }
  };

  const handleConvert = async () => {
    if (files.length === 0) {
      alert('Lütfen önce dosya seçin!');
      return;
    }

    setConverting(true);
    setProgress(dict?.downloading ?? 'Dosyalar yükleniyor...');
    setProgressPercent(10);

    const formData = new FormData();
    files.forEach((file) => formData.append('files', file));
    formData.append('outputType', outputType);
    formData.append('splitPages', splitPages ? 'true' : 'false');

    try {
      setProgressPercent(35);
      setProgress(dict?.converting ?? 'Dosyalar dönüştürülüyor...');

      const response = await fetch('/api/convert', {
        method: 'POST',
        body: formData,
      });

      if (!response.ok) {
        let message = 'Dönüştürme başarısız oldu';
        try {
          const errorJson = await response.json();
          if (errorJson?.details) {
            message = `${errorJson.error || message}: ${errorJson.details}`;
          } else if (errorJson?.error) {
            message = errorJson.error;
          }
        } catch {
          // ignore parse error
        }
        throw new Error(message);
      }

      setProgressPercent(75);
      setProgress(dict?.downloading ?? 'Çıktı dosyaları oluşturuluyor...');

      const blob = await response.blob();
      setProgressPercent(90);
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `converted-${outputType}.zip`;
      document.body.appendChild(a);
      a.click();
      window.URL.revokeObjectURL(url);
      document.body.removeChild(a);

      const nextHistory = [
        {
          id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
          outputType,
          fileCount: files.length,
          fileNames: files.map((file) => file.name),
          splitPages,
          timestamp: new Date().toISOString(),
        },
        ...history,
      ].slice(0, 5);
      persistHistory(nextHistory);

      setProgressPercent(100);
      setProgress(dict?.convertDone ?? 'Başarılı! İndirme başladı.');
      setTimeout(() => {
        setProgress('');
        setProgressPercent(0);
        setFiles([]);
        if (fileInputRef.current) {
          fileInputRef.current.value = '';
        }
      }, 3000);
    } catch (error) {
      console.error('Hata:', error);
      alert(error instanceof Error ? error.message : 'Bir hata oluştu. Lütfen tekrar deneyin.');
      setProgress('');
      setProgressPercent(0);
    } finally {
      setConverting(false);
    }
  };

  return (
    <div className={`studio-backdrop theme-${theme} min-h-screen px-4 py-8 sm:px-6 lg:px-10`}>
      <div className="grid-pattern pointer-events-none fixed inset-0 opacity-40" aria-hidden="true" />

      <main className="studio-card rise-in relative mx-auto w-full max-w-6xl overflow-hidden rounded-3xl p-5 sm:p-8 lg:p-10">
        <div className={`pointer-events-none absolute -left-24 -top-20 h-72 w-72 rounded-full blur-3xl ${currentTheme.blobA}`} aria-hidden="true" />
        <div className={`pointer-events-none absolute -bottom-24 -right-16 h-80 w-80 rounded-full blur-3xl ${currentTheme.blobB}`} aria-hidden="true" />

        <div className="relative mb-8 grid gap-6 lg:grid-cols-[1.35fr_0.65fr] lg:items-end">
          <div>
            <p className={`mb-3 inline-flex items-center rounded-full px-3 py-1 text-xs font-semibold tracking-[0.18em] ${currentTheme.badge}`}>
              {dict?.badgeTitle ?? 'DOCUMENT STUDIO'}
            </p>
            <h1 className="max-w-3xl text-3xl font-semibold leading-tight text-slate-900 sm:text-4xl lg:text-5xl">
              {heroTitle}
            </h1>
            <p className="mt-4 max-w-2xl text-sm leading-relaxed text-slate-700 sm:text-base">
              {dict?.heroDescription ?? 'Ayni panelde format sec, dosyalari birak, ciktilari numarali ZIP olarak indir. Hizli akis, temiz arayuz ve raporlanabilir sonuclar.'}
            </p>
          </div>

          <div className="rounded-2xl border border-slate-300/60 bg-white/80 p-4 shadow-sm backdrop-blur">
            <div className="mb-3 flex items-center justify-between gap-2">
              <p className="text-xs uppercase tracking-[0.16em] text-slate-500">{dict?.sessionSummary ?? 'Oturum Ozeti'}</p>
              <div className="inline-flex items-center gap-2">
                <div className="inline-flex rounded-lg border border-slate-300 bg-white p-1">
                  {(Object.keys(THEME_LABELS) as ThemeName[]).map((name) => (
                    <button
                      key={name}
                      onClick={() => setTheme(name)}
                      className={`rounded-md px-2 py-1 text-[11px] font-semibold transition ${
                        theme === name ? currentTheme.selectorActive : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      {THEME_LABELS[name]}
                    </button>
                  ))}
                </div>
                <div className="inline-flex rounded-lg border border-slate-300 bg-white p-1">
                  <button
                    onClick={() => setLang('tr')}
                    className={`rounded-md px-2 py-1 text-[11px] font-semibold transition ${lang === 'tr' ? currentTheme.selectorActive : 'text-slate-600 hover:bg-slate-100'}`}>
                    TR
                  </button>
                  <button
                    onClick={() => setLang('en')}
                    className={`rounded-md px-2 py-1 text-[11px] font-semibold transition ${lang === 'en' ? currentTheme.selectorActive : 'text-slate-600 hover:bg-slate-100'}`}>
                    EN
                  </button>
                </div>
              </div>
            </div>

            <div className="mt-3 grid grid-cols-2 gap-3">
              <div className="rounded-xl bg-slate-100/80 p-3">
                <p className="text-xs text-slate-500">{dict?.readyFiles ?? 'Hazir Dosya'}</p>
                <p className="text-2xl font-semibold text-slate-900">{files.length}</p>
              </div>
              <div className="rounded-xl bg-slate-100/80 p-3">
                <p className="text-xs text-slate-500">{dict?.activeMode ?? 'Aktif Mod'}</p>
                <p className="text-lg font-semibold text-slate-900">{outputType.toUpperCase()}</p>
              </div>
            </div>
            <div className="mt-3 grid grid-cols-1 gap-3">
              <div className="rounded-xl bg-slate-100/80 p-3">
                <p className="text-xs text-slate-500">{dict?.visitorLabel ?? 'Ziyaretci'}</p>
                <p className="text-2xl font-semibold text-slate-900">{visitorCount ?? '-'}</p>
              </div>
            </div>
          </div>
        </div>

        <section className="mb-6">
          <div className="grid grid-cols-1 gap-2 rounded-2xl border border-slate-300/60 bg-white/75 p-2 sm:grid-cols-3">
            <button
              onClick={() => setOutputType('toPdf')}
              className={`rounded-xl px-4 py-3 text-left text-sm font-semibold transition duration-200 ${
                outputType === 'toPdf' ? currentTheme.tabActive : 'bg-transparent text-slate-700 hover:bg-slate-100'
              }`}
            >
              <p>{dict?.tabs?.toPdf ?? 'toPDF'}</p>
                <p className={`mt-1 text-xs font-medium ${outputType === 'toPdf' ? currentTheme.tabSubActive : 'text-slate-500'}`}>
                  {dict?.tabSub?.toPdf ?? 'Belge standardizasyonu'}
                </p>
            </button>

            <button
              onClick={() => setOutputType('toXls')}
              className={`rounded-xl px-4 py-3 text-left text-sm font-semibold transition duration-200 ${
                outputType === 'toXls' ? currentTheme.tabActive : 'bg-transparent text-slate-700 hover:bg-slate-100'
              }`}
            >
              <p>{dict?.tabs?.toXls ?? 'toXLS'}</p>
              <p className={`mt-1 text-xs font-medium ${outputType === 'toXls' ? currentTheme.tabSubActive : 'text-slate-500'}`}>
                {dict?.tabSub?.toXls ?? 'Veri odakli raporlama'}
              </p>
            </button>

            <button
              onClick={() => setOutputType('toJpg')}
              className={`rounded-xl px-4 py-3 text-left text-sm font-semibold transition duration-200 ${
                outputType === 'toJpg' ? currentTheme.tabActive : 'bg-transparent text-slate-700 hover:bg-slate-100'
              }`}
            >
              <p>{dict?.tabs?.toJpg ?? 'toJPG'}</p>
              <p className={`mt-1 text-xs font-medium ${outputType === 'toJpg' ? currentTheme.tabSubActive : 'text-slate-500'}`}>
                {dict?.tabSub?.toJpg ?? 'Sunum icin gorsel cikti'}
              </p>
            </button>
          </div>

          <div className="mt-3 grid gap-2 rounded-2xl border border-slate-300/60 bg-white/70 p-4 sm:grid-cols-[1fr_auto] sm:items-center">
            <p className="text-sm text-slate-700">{dict?.modes?.[outputType] ?? MODE_DESCRIPTIONS[outputType]}</p>
            <p className="text-xs uppercase tracking-[0.1em] text-slate-500">
              Desteklenen: <span className="font-semibold text-slate-700">{MODE_SUPPORTS[outputType]}</span>
            </p>
          </div>
        </section>

        <section
          onDrop={(e) => {
            e.preventDefault();
            if (e.dataTransfer.files) {
              setFiles(Array.from(e.dataTransfer.files));
            }
          }}
          onDragOver={(e) => e.preventDefault()}
          onClick={() => fileInputRef.current?.click()}
          className={`group relative mb-6 cursor-pointer overflow-hidden rounded-2xl border border-dashed px-6 py-12 text-center transition ${currentTheme.dropZone}`}
        >
          <div className={`pointer-events-none absolute inset-0 opacity-70 ${currentTheme.dropOverlay}`} aria-hidden="true" />
          <div className="relative">
            <p className="mb-3 text-5xl transition group-hover:scale-105">🗂️</p>
            <p className="text-lg font-semibold text-slate-800 sm:text-xl">{dict?.drop?.title ?? 'Dosyalari surukleyip birakin'}</p>
            <p className="mt-2 text-sm text-slate-600">{dict?.drop?.hint ?? 'veya tiklayip bilgisayarinizdan secin'}</p>
          </div>
          <input
            ref={fileInputRef}
            type="file"
            multiple
            accept={INPUT_ACCEPTS[outputType]}
            onChange={(e) => {
              if (e.target.files) {
                setFiles(Array.from(e.target.files));
              }
            }}
            className="hidden"
          />
        </section>

        {outputType === 'toPdf' && (
          <section className={`mb-6 rounded-2xl border p-4 ${currentTheme.splitBox}`}>
            <label className="flex cursor-pointer items-start gap-3">
              <input
                type="checkbox"
                checked={splitPages}
                onChange={(e) => setSplitPages(e.target.checked)}
                className={`mt-1 h-4 w-4 ${currentTheme.splitInput}`}
              />
              <div>
                <p className={`font-semibold ${currentTheme.splitHeading}`}>{dict?.splitHeading ?? 'Parcalara Bol'}</p>
                <p className={`text-sm ${currentTheme.splitText}`}>
                  {dict?.splitText ?? 'Acikken her dokuman sayfa sayfa ayrilir ve ZIP icinde 1.pdf, 2.pdf, 3.pdf... olarak indirilir.'}
                </p>
              </div>
            </label>
          </section>
        )}

        {files.length > 0 && (
          <section className="mb-6 rounded-2xl border border-slate-300/70 bg-white/75 p-4">
            <h3 className="mb-3 text-sm font-semibold uppercase tracking-[0.1em] text-slate-600">
              {dict?.selectedFilesHeader ?? 'Secilen Dosyalar'} ({files.length})
            </h3>
            <div className="max-h-64 space-y-2 overflow-y-auto pr-1">
              {files.map((file, index) => (
                <div key={index} className="flex items-center justify-between rounded-xl border border-slate-200 bg-slate-50/80 p-3">
                  <div className="flex min-w-0 items-center gap-3">
                    <span className="text-xl">📎</span>
                    <div className="min-w-0">
                      <p className="truncate font-medium text-slate-800">{file.name}</p>
                      <p className="font-mono text-xs text-slate-500">{(file.size / 1024).toFixed(2)} KB</p>
                    </div>
                  </div>
                  <button
                    onClick={() => setFiles(files.filter((_, fileIndex) => fileIndex !== index))}
                    className="rounded-lg px-2 py-1 text-lg font-bold text-rose-600 transition hover:bg-rose-50 hover:text-rose-700"
                  >
                    ×
                  </button>
                </div>
              ))}
            </div>
          </section>
        )}

        <button
          onClick={handleConvert}
          disabled={converting || files.length === 0}
          className={`w-full rounded-2xl py-4 text-lg font-semibold transition ${
            converting || files.length === 0 ? 'cursor-not-allowed bg-slate-300 text-slate-500' : currentTheme.cta
          }`}
        >
          {converting
            ? (dict?.convertingEmoji ?? '🔄 Donusturuluyor...')
            : `🚀 ${outputType === 'toPdf' && splitPages ? (dict?.pdfSplit ?? "PDF'e Dönüştür (Sayfa Sayfa)") : ctaLabel}`}
        </button>

        {progress && (
          <div className={`mt-4 rounded-2xl border-2 px-5 py-4 text-center text-sm font-medium ${currentTheme.progress}`}>
            <div className="flex items-center justify-between gap-4 text-left">
              <span className="font-semibold">{progress}</span>
              <span className="shrink-0 text-sm font-bold tabular-nums uppercase tracking-widest">
                {progressPercent}%
              </span>
            </div>
            <div className="mt-4 h-6 overflow-hidden rounded-full border-2 border-slate-400 bg-slate-200 shadow-md">
              <div
                className={`relative h-full rounded-full transition-all duration-300 ease-out ${currentTheme.progressFill}`}
                style={{ width: `${progressPercent > 0 ? Math.max(progressPercent, 5) : 0}%` }}
              />
            </div>
          </div>
        )}

        <section className="mt-6 rounded-2xl border border-slate-300/70 bg-white/75 p-4">
          <div className="mb-3 flex items-end justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold uppercase tracking-[0.1em] text-slate-600">
                {dict?.historyHeading ?? 'Conversion History'}
              </h3>
              <p className="mt-1 text-sm text-slate-500">
                {dict?.historySubtitle ?? 'Your latest successful conversions are saved locally in this browser.'}
              </p>
            </div>
          </div>

          {history.length === 0 ? (
            <p className="rounded-xl border border-dashed border-slate-300 bg-slate-50 px-4 py-6 text-sm text-slate-500">
              {dict?.historyEmpty ?? 'No conversions yet. Your finished jobs will appear here.'}
            </p>
          ) : (
            <div className="space-y-2">
              {history.map((item) => {
                const dateText = new Intl.DateTimeFormat(lang === 'tr' ? 'tr-TR' : 'en-US', {
                  dateStyle: 'medium',
                  timeStyle: 'short',
                }).format(new Date(item.timestamp));

                const historyLabel = dict?.cta?.[item.outputType] ?? CTA_LABELS[item.outputType];
                const fileNames = Array.isArray(item.fileNames) ? item.fileNames : [];
                const fileSummary = fileNames.length > 0 ? fileNames.slice(0, 2).join(', ') : (dict?.historyNoFiles ?? 'No file names saved');
                const itemTone =
                  item.outputType === 'toPdf'
                    ? 'border-blue-200 bg-blue-50/90 text-blue-900'
                    : item.outputType === 'toXls'
                      ? 'border-emerald-200 bg-emerald-50/90 text-emerald-900'
                      : 'border-orange-200 bg-orange-50/90 text-orange-900';

                return (
                  <div key={item.id} className="flex flex-col gap-3 rounded-2xl border border-slate-200 bg-white/90 px-4 py-4 shadow-sm transition hover:-translate-y-0.5 hover:shadow-md sm:flex-row sm:items-start sm:justify-between">
                    <div className="flex min-w-0 gap-3">
                      <div className={`mt-1 h-10 w-1.5 rounded-full ${itemTone}`} aria-hidden="true" />
                      <div className="min-w-0">
                        <div className="flex flex-wrap items-center gap-2">
                          <p className="font-semibold text-slate-800">{historyLabel}</p>
                          <span className={`rounded-full border px-2.5 py-0.5 text-[11px] font-semibold uppercase tracking-[0.12em] ${itemTone}`}>
                            {item.fileCount} {dict?.selectedFilesHeader ?? 'Files'}
                          </span>
                          <span className="rounded-full border border-slate-200 bg-slate-50 px-2.5 py-0.5 text-[11px] font-medium uppercase tracking-[0.12em] text-slate-500">
                            {item.splitPages ? (dict?.historySplitPages ?? 'Split pages') : (dict?.historySingleFile ?? 'Single file')}
                          </span>
                        </div>
                        <p className="mt-2 text-xs text-slate-500">
                          {(dict?.historyFilesLabel ?? 'Files') + ': '}
                          {fileSummary}
                          {fileNames.length > 2
                            ? ` +${fileNames.length - 2} ${dict?.historyMoreSuffix ?? 'more'}`
                            : ''}
                        </p>
                      </div>
                    </div>
                    <div className="text-sm font-medium text-slate-500 sm:pt-1">{dateText}</div>
                  </div>
                );
              })}
            </div>
          )}
        </section>
      </main>
    </div>
  );
}
