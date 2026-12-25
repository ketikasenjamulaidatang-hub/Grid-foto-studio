import { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Download,
  FileCode2,
  FileSpreadsheet,
  FolderOpen,
  Image as ImageIcon,
  Monitor,
  RefreshCw,
  Search,
  SlidersHorizontal,
  Smartphone,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  CellMatchResult,
  IndexedPhoto,
  LogEntry,
  ProcessSettings,
  RowMatchResult,
  SheetConfig,
} from '../types/app';
import { formatCategoryLabel } from '../lib/defaultProfiles';
import { usePWAInstall } from '../hooks/usePWAInstall';

type RowFilter = 'all' | 'complete' | 'missing' | 'manual';

interface WorkspaceViewProps {
  excelFileName: string | null;
  sheets: SheetConfig[];
  photos: IndexedPhoto[];
  settings: ProcessSettings;
  rows: RowMatchResult[];
  stats: {
    totalIds: number;
    totalCells: number;
    matched: number;
    manual: number;
    missing: number;
    error: number;
    formulas: number;
  };
  logs: LogEntry[];
  isExporting: boolean;
  exportProgress: number;
  exportStatus: string;
  onUploadExcel: (file: File) => void;
  onClearExcel: () => void;
  onDownloadSampleTemplate: () => void;
  onUploadPhotos: (files: FileList | File[], append: boolean) => void;
  onClearPhotos: () => void;
  onToggleSheet: (sheetName: string) => void;
  onUpdateSettings: (partial: Partial<ProcessSettings>) => void;
  onExportExcel: () => void;
  onInspectCell: (cell: CellMatchResult) => void;
  onDownloadPython: () => void;
  onGoToMapping: () => void;
  onGoToPython: () => void;
}

export function WorkspaceView({
  excelFileName,
  sheets,
  photos,
  settings,
  rows,
  stats,
  logs,
  isExporting,
  exportProgress,
  exportStatus,
  onUploadExcel,
  onClearExcel,
  onDownloadSampleTemplate,
  onUploadPhotos,
  onClearPhotos,
  onToggleSheet,
  onUpdateSettings,
  onExportExcel,
  onInspectCell,
  onDownloadPython,
  onGoToMapping,
  onGoToPython,
}: WorkspaceViewProps) {
  const excelInputRef = useRef<HTMLInputElement>(null);
  const folderInputRef = useRef<HTMLInputElement>(null);
  const filesInputRef = useRef<HTMLInputElement>(null);
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();

  const [filter, setFilter] = useState<RowFilter>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [activeSheetFilter, setActiveSheetFilter] = useState<string>('ALL');
  const [showLogs, setShowLogs] = useState(false);
  const [showIOSHint, setShowIOSHint] = useState(false);
  const [dragExcel, setDragExcel] = useState(false);

  const enabledSheets = useMemo(() => sheets.filter((s) => s.enabled), [sheets]);
  const heicCount = useMemo(() => photos.filter((p) => p.isHeic).length, [photos]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return rows.filter((row) => {
      if (activeSheetFilter !== 'ALL' && row.sheetName !== activeSheetFilter) return false;
      if (q && !row.poleId.toLowerCase().includes(q) && !row.sheetName.toLowerCase().includes(q)) {
        return false;
      }
      const vals = row.orderedCategories.map((c) => row.cells[c]);
      if (filter === 'complete') {
        return vals.length > 0 && vals.every((c) => c.source === 'auto' || c.source === 'manual');
      }
      if (filter === 'missing') {
        return vals.some((c) => c.source === 'missing' || c.source === 'error');
      }
      if (filter === 'manual') {
        return vals.some((c) => c.source === 'manual') || Boolean(row.isManualRow);
      }
      return true;
    });
  }, [rows, filter, searchQuery, activeSheetFilter]);

  const allDisplayColumns = useMemo(() => {
    const cols: string[] = [];
    for (const r of filteredRows) {
      for (const c of r.orderedCategories) {
        if (!cols.includes(c)) cols.push(c);
      }
    }
    return cols;
  }, [filteredRows]);

  const canExport = Boolean(excelFileName) && enabledSheets.length > 0 && rows.length > 0 && !isExporting;

  return (
    <div className="grid grid-cols-1 gap-6 lg:grid-cols-[356px_1fr] lg:items-start">
      {/* Left Control Column */}
      <aside className="space-y-4">
        {/* 1. Template Excel */}
        <section className="rounded-xl border border-[#E2E8F0] bg-white p-4">
          <div className="flex items-center justify-between gap-2">
            <h2 className="text-sm font-semibold text-[#0F172A]">1. Template Excel (.xlsx)</h2>
            {excelFileName && (
              <button
                type="button"
                onClick={onClearExcel}
                className="text-xs text-[#64748B] transition-colors hover:text-[#B91C1C]"
              >
                Ganti
              </button>
            )}
          </div>

          <input
            ref={excelInputRef}
            type="file"
            accept=".xlsx"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onUploadExcel(f);
              e.target.value = '';
            }}
          />

          {!excelFileName ? (
            <div
              onDragOver={(e) => {
                e.preventDefault();
                setDragExcel(true);
              }}
              onDragLeave={() => setDragExcel(false)}
              onDrop={(e) => {
                e.preventDefault();
                setDragExcel(false);
                const f = e.dataTransfer.files?.[0];
                if (f && f.name.toLowerCase().endsWith('.xlsx')) {
                  onUploadExcel(f);
                }
              }}
              className={`mt-3 rounded-lg border border-dashed p-4 text-center transition-colors ${
                dragExcel
                  ? 'border-[#0F4C81] bg-[#EFF6FF]'
                  : 'border-[#CBD5E1] bg-[#F8FAFC]'
              }`}
            >
              <FileSpreadsheet className="mx-auto h-6 w-6 text-[#0F4C81]" />
              <p className="mt-2 text-xs font-medium text-[#0F172A]">
                Seret file .xlsx ke sini atau pilih file
              </p>
              <p className="mt-1 text-[11px] text-[#64748B]">
                Mendukung multi-sheet &amp; merged cells otomatis.
              </p>
              <div className="mt-3 flex items-center justify-center gap-2">
                <button
                  type="button"
                  onClick={() => excelInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F4C81] px-3.5 py-2 text-xs font-medium text-white transition-colors hover:bg-[#0B3A63] whitespace-nowrap shrink-0"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Pilih Excel
                </button>
              </div>
              <button
                type="button"
                onClick={onDownloadSampleTemplate}
                className="mt-2.5 text-[11px] font-medium text-[#0F4C81] hover:underline"
              >
                Belum punya file? Unduh contoh template .xlsx
              </button>
            </div>
          ) : (
            <div className="mt-3 space-y-2.5">
              <div className="flex items-start justify-between gap-2 rounded-lg bg-[#F8FAFC] p-3">
                <div className="min-w-0">
                  <p className="truncate text-xs font-semibold text-[#0F172A]">{excelFileName}</p>
                  <p className="mt-0.5 text-[11px] text-[#64748B] tabular-nums">
                    {sheets.length} sheet · {enabledSheets.length} aktif ·{' '}
                    <span className="font-medium text-[#15803D]">
                      {sheets.reduce((sum, s) => sum + s.formulaCount, 0)} rumus aman
                    </span>
                  </p>
                </div>
                <button
                  type="button"
                  onClick={onGoToMapping}
                  className="shrink-0 text-[11px] font-medium text-[#0F4C81] hover:underline whitespace-nowrap"
                >
                  Atur Kolom
                </button>
              </div>

              {/* Multi-sheet selector */}
              <div className="space-y-1">
                <p className="text-[11px] font-medium text-[#475569]">Sheet yang diproses:</p>
                <div className="max-h-36 space-y-1 overflow-y-auto pr-1">
                  {sheets.map((s) => (
                    <label
                      key={s.name}
                      className="flex cursor-pointer items-center justify-between gap-2 rounded-md px-2 py-1.5 text-xs transition-colors hover:bg-[#F1F5F9]"
                    >
                      <span className="flex min-w-0 items-center gap-2">
                        <input
                          type="checkbox"
                          checked={s.enabled}
                          onChange={() => onToggleSheet(s.name)}
                          className="h-3.5 w-3.5 rounded border-[#CBD5E1] text-[#0F4C81] focus:ring-[#0F4C81]"
                        />
                        <span
                          className={`truncate font-medium ${
                            s.isTestcom && !s.enabled ? 'text-[#94A3B8] line-through' : 'text-[#0F172A]'
                          }`}
                        >
                          {s.name}
                        </span>
                      </span>
                      <span
                        className={`shrink-0 text-[11px] tabular-nums ${
                          s.isTestcom && !s.enabled ? 'text-[#94A3B8]' : 'text-[#64748B]'
                        }`}
                      >
                        {s.isTestcom && !s.enabled
                          ? 'testcom · dilewati'
                          : s.groups.some((g) => g.headerAssetId)
                          ? `${s.profileKey} · ${s.groups.filter((g) => g.headerAssetId).length} blok`
                          : `${s.profileKey} · ${s.detectedIdCount} ID`}
                      </span>
                    </label>
                  ))}
                </div>
              </div>
            </div>
          )}
        </section>

        {/* 2. Folder Foto */}
        <section className="rounded-xl border border-[#E2E8F0] bg-white p-4">
          <div className="flex items-center justify-between gap-2">
            <h2 className="text-sm font-semibold text-[#0F172A]">2. Folder Induk Foto</h2>
            {photos.length > 0 && (
              <button
                type="button"
                onClick={onClearPhotos}
                className="inline-flex items-center gap-1 text-xs text-[#64748B] transition-colors hover:text-[#B91C1C]"
              >
                <Trash2 className="h-3 w-3" />
                Bersihkan
              </button>
            )}
          </div>

          <input
            ref={folderInputRef}
            type="file"
            multiple
            webkitdirectory=""
            className="hidden"
            onChange={(e) => {
              if (e.target.files?.length) onUploadPhotos(e.target.files, photos.length > 0);
              e.target.value = '';
            }}
          />
          <input
            ref={filesInputRef}
            type="file"
            multiple
            accept="image/*,.heic,.heif,.jfif,.bmp"
            className="hidden"
            onChange={(e) => {
              if (e.target.files?.length) onUploadPhotos(e.target.files, photos.length > 0);
              e.target.value = '';
            }}
          />

          <div className="mt-3 flex gap-2">
            <button
              type="button"
              onClick={() => folderInputRef.current?.click()}
              className="flex flex-1 items-center justify-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap"
            >
              <FolderOpen className="h-3.5 w-3.5 text-[#0F4C81]" />
              {photos.length > 0 ? 'Tambah Folder' : 'Pilih Folder'}
            </button>
            <button
              type="button"
              onClick={() => filesInputRef.current?.click()}
              className="flex items-center justify-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
            >
              <ImageIcon className="h-3.5 w-3.5 text-[#475569]" />
              File Foto
            </button>
          </div>

          {photos.length > 0 ? (
            <div className="mt-3 space-y-1 text-xs text-[#475569]">
              <p className="tabular-nums">
                <strong className="font-semibold text-[#0F172A]">{photos.length}</strong> foto
                terindeks dari struktur folder lokal (diproses langsung di browser).
              </p>
              {heicCount > 0 && (
                <p className="flex items-start gap-1.5 rounded-md bg-[#FFFBEB] px-2.5 py-1.5 text-[11px] text-[#92400E]">
                  <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                  <span>
                    {heicCount} file HEIC terdeteksi. Untuk konversi HEIC otomatis, unduh{' '}
                    <button
                      type="button"
                      onClick={onGoToPython}
                      className="font-semibold underline"
                    >
                      Skrip Python v3.4
                    </button>
                    .
                  </span>
                </p>
              )}
            </div>
          ) : (
            <p className="mt-2.5 text-[11px] text-[#64748B]">
              Struktur subfolder dipertahankan (mis. <span className="font-mono">T6-001/label.jpg</span>). Mendukung JPG, PNG, WebP, BMP, JFIF.
            </p>
          )}
        </section>

        {/* 3. Pengaturan */}
        <section className="rounded-xl border border-[#E2E8F0] bg-white p-4">
          <div className="flex items-center gap-2">
            <SlidersHorizontal className="h-3.5 w-3.5 text-[#475569]" />
            <h2 className="text-sm font-semibold text-[#0F172A]">3. Mode &amp; Kompresi</h2>
          </div>

          <div className="mt-3 space-y-3">
            {/* Match Mode */}
            <div>
              <span className="text-[11px] font-medium text-[#475569]">Mode Pencocokan Foto</span>
              <div className="mt-1 grid grid-cols-2 gap-1 rounded-lg bg-[#F1F5F9] p-1">
                <button
                  type="button"
                  onClick={() => onUpdateSettings({ matchMode: 'HEADER_CODE' })}
                  className={`rounded-md px-2 py-1.5 text-[11px] font-medium transition-colors whitespace-nowrap ${
                    settings.matchMode === 'HEADER_CODE'
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  1 Foto / Kode
                </button>
                <button
                  type="button"
                  onClick={() => onUpdateSettings({ matchMode: 'CATEGORY' })}
                  className={`rounded-md px-2 py-1.5 text-[11px] font-medium transition-colors whitespace-nowrap ${
                    settings.matchMode === 'CATEGORY'
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  Multi-Kategori
                </button>
              </div>
              <p className="mt-1 text-[10.5px] text-[#64748B]">
                {settings.matchMode === 'HEADER_CODE'
                  ? 'Hanya sheet OPM ODC(...) / OPM ODP(...) (bukan testcom) -> kolom FOTO 1550 memakai ID ODC/ODP di header atas tiap kolom.'
                  : 'Cocokkan beberapa kolom kategori (Input, Port, Aksesoris, Label, Pondasi, Full).'}
              </p>
            </div>

            {/* Mode */}
            <div>
              <span className="text-[11px] font-medium text-[#475569]">Sumber ID</span>
              <div className="mt-1 grid grid-cols-2 gap-1 rounded-lg bg-[#F1F5F9] p-1">
                <button
                  type="button"
                  onClick={() => onUpdateSettings({ mode: 'BATCH' })}
                  className={`rounded-md px-2 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                    settings.mode === 'BATCH'
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  Batch Excel
                </button>
                <button
                  type="button"
                  onClick={() => onUpdateSettings({ mode: 'MANUAL' })}
                  className={`rounded-md px-2 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                    settings.mode === 'MANUAL'
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  ID Manual
                </button>
              </div>
            </div>

            {settings.mode === 'MANUAL' && (
              <div>
                <label className="text-[11px] font-medium text-[#475569]">
                  Daftar ID (pisahkan spasi, koma, atau baris baru)
                </label>
                <textarea
                  rows={3}
                  value={settings.manualIdsRaw}
                  onChange={(e) => onUpdateSettings({ manualIdsRaw: e.target.value })}
                  placeholder="Contoh: T6-001, T6-002&#10;WI-RBG-CJ.KNM-001"
                  className="mt-1 w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-2 font-mono text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
                />
              </div>
            )}

            {/* Fit */}
            <div>
              <span className="text-[11px] font-medium text-[#475569]">Penyesuaian Gambar</span>
              <div className="mt-1 grid grid-cols-3 gap-1 rounded-lg bg-[#F1F5F9] p-1">
                <button
                  type="button"
                  onClick={() => onUpdateSettings({ fitMode: 'STRETCH' })}
                  className={`rounded-md px-1.5 py-1.5 text-[11px] font-medium transition-colors whitespace-nowrap ${
                    settings.fitMode === 'STRETCH'
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  Pas Sel
                </button>
                <button
                  type="button"
                  onClick={() => onUpdateSettings({ fitMode: 'FIT' })}
                  className={`rounded-md px-1.5 py-1.5 text-[11px] font-medium transition-colors whitespace-nowrap ${
                    settings.fitMode === 'FIT'
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  Fit Utuh
                </button>
                <button
                  type="button"
                  onClick={() => onUpdateSettings({ fitMode: 'FILL' })}
                  className={`rounded-md px-1.5 py-1.5 text-[11px] font-medium transition-colors whitespace-nowrap ${
                    settings.fitMode === 'FILL'
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  Fill / Crop
                </button>
              </div>
              <p className="mt-1 text-[10.5px] text-[#64748B]">
                {settings.fitMode === 'STRETCH'
                  ? 'Memenuhi seluruh kolom biru/sel Excel tanpa memotong angka OPM.'
                  : settings.fitMode === 'FIT'
                  ? 'Proporsi asli utuh tanpa crop, otomatis diperbesar ke batas sel.'
                  : 'Memenuhi seluruh sel dengan crop tengah agar proporsi tidak tertarik.'}
              </p>
            </div>

            {/* Numeric inputs */}
            <div className="grid grid-cols-2 gap-2.5">
              <label className="block">
                <span className="text-[11px] font-medium text-[#475569]">Kualitas (%)</span>
                <input
                  type="number"
                  min={40}
                  max={95}
                  value={settings.quality}
                  onChange={(e) =>
                    onUpdateSettings({
                      quality: Math.max(40, Math.min(95, Number(e.target.value) || 72)),
                    })
                  }
                  className="mt-1 w-full rounded-lg border border-[#CBD5E1] px-2.5 py-1.5 font-mono text-xs tabular-nums text-[#0F172A] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
                />
              </label>

              <label className="block">
                <span className="text-[11px] font-medium text-[#475569]">Maks. Ukuran (KB)</span>
                <input
                  type="number"
                  min={15}
                  max={500}
                  value={settings.maxKb}
                  onChange={(e) =>
                    onUpdateSettings({
                      maxKb: Math.max(15, Math.min(500, Number(e.target.value) || 90)),
                    })
                  }
                  className="mt-1 w-full rounded-lg border border-[#CBD5E1] px-2.5 py-1.5 font-mono text-xs tabular-nums text-[#0F172A] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
                />
              </label>

              <label className="block">
                <span className="text-[11px] font-medium text-[#475569]">Padding Sel (px)</span>
                <input
                  type="number"
                  min={0}
                  max={24}
                  value={settings.padPx}
                  onChange={(e) =>
                    onUpdateSettings({
                      padPx: Math.max(0, Math.min(24, Number(e.target.value) || 0)),
                    })
                  }
                  className="mt-1 w-full rounded-lg border border-[#CBD5E1] px-2.5 py-1.5 font-mono text-xs tabular-nums text-[#0F172A] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
                />
              </label>

              <label className="block">
                <span className="text-[11px] font-medium text-[#475569]">DPI Scale</span>
                <input
                  type="number"
                  step={0.1}
                  min={0.5}
                  max={2.0}
                  value={settings.dpiScale}
                  onChange={(e) =>
                    onUpdateSettings({
                      dpiScale: Math.max(0.5, Math.min(2.0, Number(e.target.value) || 1.0)),
                    })
                  }
                  className="mt-1 w-full rounded-lg border border-[#CBD5E1] px-2.5 py-1.5 font-mono text-xs tabular-nums text-[#0F172A] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
                />
              </label>
            </div>

            <label className="flex cursor-pointer items-center gap-2 text-xs text-[#334155]">
              <input
                type="checkbox"
                checked={settings.autoRotateExif}
                onChange={(e) => onUpdateSettings({ autoRotateExif: e.target.checked })}
                className="h-3.5 w-3.5 rounded border-[#CBD5E1] text-[#0F4C81] focus:ring-[#0F4C81]"
              />
              Auto-rotate berdasarkan orientasi EXIF
            </label>

            <button
              type="button"
              disabled={!canExport}
              onClick={onExportExcel}
              className={`flex w-full items-center justify-center gap-2 rounded-lg px-4 py-2.5 text-sm font-medium transition-colors whitespace-nowrap ${
                canExport
                  ? 'bg-[#0F4C81] text-white hover:bg-[#0B3A63]'
                  : 'cursor-not-allowed bg-[#E2E8F0] text-[#94A3B8]'
              }`}
            >
              {isExporting ? (
                <>
                  <RefreshCw className="h-4 w-4 animate-spin" />
                  Memproses ({exportProgress}%)
                </>
              ) : (
                <>
                  <Download className="h-4 w-4" />
                  Proses &amp; Unduh Output .xlsx
                </>
              )}
            </button>

            {isExporting && (
              <div className="space-y-1.5">
                <div className="h-1.5 w-full overflow-hidden rounded-full bg-[#E2E8F0]">
                  <div
                    className="h-full bg-[#0F4C81] transition-all duration-150"
                    style={{ width: `${exportProgress}%` }}
                  />
                </div>
                <p className="truncate text-[11px] text-[#475569]">{exportStatus}</p>
              </div>
            )}
          </div>
        </section>
      </aside>

      {/* Right Main Preview Area */}
      <main className="min-w-0 space-y-4">
        {!excelFileName ? (
          <div className="rounded-xl border border-[#E2E8F0] bg-white p-8 sm:p-10">
            <h1 className="text-2xl font-semibold tracking-tight text-[#0F172A] [text-wrap:balance]">
              Input foto sesuai kode header, port, ODC &amp; ODP tanpa menghapus rumus Excel
            </h1>
            <p className="mt-2.5 max-w-[64ch] text-sm leading-relaxed text-[#475569]">
              Mendukung template <span className="font-mono text-xs">.xlsx</span> berumus — aplikasi hanya membaca nilai hasil rumus untuk pencocokan lalu menyisipkan gambar ke kotak foto tanpa mengubah atau menghapus satu pun rumus (<span className="font-mono text-xs">=VLOOKUP</span>, <span className="font-mono text-xs">=IF</span>, <span className="font-mono text-xs">=A1&amp;B1</span>, dll.).
            </p>

            {/* 3 steps clean hairline list */}
            <div className="mt-8 grid grid-cols-1 gap-6 border-t border-[#E2E8F0] pt-6 sm:grid-cols-3">
              <div>
                <p className="font-mono text-xs font-medium text-[#0F4C81]">01</p>
                <h3 className="mt-1 text-sm font-semibold text-[#0F172A]">Unggah Template Excel</h3>
                <p className="mt-1 text-xs leading-relaxed text-[#64748B]">
                  Aplikasi langsung membaca nama sheet, baris header, ukuran kolom, dan sel merge tanpa mengubah format asli.
                </p>
              </div>
              <div>
                <p className="font-mono text-xs font-medium text-[#0F4C81]">02</p>
                <h3 className="mt-1 text-sm font-semibold text-[#0F172A]">Pilih Folder Foto</h3>
                <p className="mt-1 text-xs leading-relaxed text-[#64748B]">
                  Pencocokan otomatis per ID &amp; kata kunci, tetap menolak child suffix (-L1, -L2) saat mencari induk ODC.
                </p>
              </div>
              <div>
                <p className="font-mono text-xs font-medium text-[#0F4C81]">03</p>
                <h3 className="mt-1 text-sm font-semibold text-[#0F172A]">Pratinjau &amp; Unduh</h3>
                <p className="mt-1 text-xs leading-relaxed text-[#64748B]">
                  Klik sel mana pun untuk mengganti foto yang kurang, lalu unduh 1 file <span className="font-mono">.xlsx</span> atau kode Python v3.4.
                </p>
              </div>
            </div>

            {/* Primary CTA */}
            <div className="mt-7 flex flex-wrap items-center gap-3">
              <button
                type="button"
                onClick={() => excelInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F4C81] px-4 py-2 text-xs font-medium text-white transition-colors hover:bg-[#0B3A63] whitespace-nowrap shrink-0"
              >
                <Upload className="h-3.5 w-3.5" />
                Unggah Template .xlsx Sekarang
              </button>
              <button
                type="button"
                onClick={onDownloadSampleTemplate}
                className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
              >
                <Download className="h-3.5 w-3.5" />
                Unduh Contoh Template
              </button>
            </div>

            {/* Rilis Aplikasi: PWA / Android & Desktop Windows .exe */}
            <div className="mt-8 border-t border-[#E2E8F0] pt-6">
              <h2 className="text-sm font-semibold text-[#0F172A]">
                Rilis Aplikasi — Web/PWA &amp; Desktop Windows (.exe)
              </h2>
              <p className="mt-1 text-xs text-[#64748B]">
                Semua versi menjalankan pencocokan foto dan ekspor Excel secara lokal dengan perlindungan rumus yang sama.
              </p>

              <div className="mt-4 grid grid-cols-1 gap-3.5 sm:grid-cols-2">
                {/* Versi Web / PWA / Android */}
                <div className="flex flex-col justify-between rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-4">
                  <div>
                    <div className="flex items-center gap-2">
                      <Smartphone className="h-4 w-4 text-[#0F4C81]" />
                      <h3 className="text-xs font-semibold text-[#0F172A]">
                        Web &amp; Android (PWA)
                      </h3>
                    </div>
                    <p className="mt-2 text-xs leading-relaxed text-[#475569]">
                      Dapat dipasang langsung ke layar utama HP Android/iOS dan bekerja offline. Untuk file <span className="font-mono">.apk</span>, masukkan URL hasil Publish ke <span className="font-mono">pwabuilder.com</span>.
                    </p>
                  </div>

                  <div className="mt-4">
                    {isInstalled ? (
                      <span className="inline-flex items-center gap-1.5 text-xs font-medium text-[#15803D]">
                        <CheckCircle2 className="h-3.5 w-3.5" />
                        Terpasang sebagai aplikasi
                      </span>
                    ) : isInstallable ? (
                      <button
                        type="button"
                        onClick={install}
                        className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F4C81] px-3.5 py-2 text-xs font-medium text-white transition-colors hover:bg-[#0B3A63] whitespace-nowrap shrink-0"
                      >
                        <Smartphone className="h-3.5 w-3.5" />
                        Pasang App (PWA)
                      </button>
                    ) : isIOS ? (
                      <div className="space-y-2">
                        <button
                          type="button"
                          onClick={() => setShowIOSHint((prev) => !prev)}
                          className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3.5 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
                        >
                          <Smartphone className="h-3.5 w-3.5 text-[#0F4C81]" />
                          Cara Pasang di iOS
                        </button>
                        {showIOSHint && (
                          <p className="text-[11px] leading-relaxed text-[#475569]">
                            Ketuk <strong>Bagikan (Share)</strong> di Safari → pilih <strong>Tambahkan ke Layar Utama</strong>.
                          </p>
                        )}
                      </div>
                    ) : (
                      <p className="text-[11px] text-[#64748B]">
                        Buka di Chrome/Edge lalu pilih menu <strong>Install App</strong> atau tombol <strong>Pasang App</strong> di header.
                      </p>
                    )}
                  </div>
                </div>

                {/* Versi Desktop Windows EXE */}
                <div className="flex flex-col justify-between rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-4">
                  <div>
                    <div className="flex items-center gap-2">
                      <Monitor className="h-4 w-4 text-[#0F4C81]" />
                      <h3 className="text-xs font-semibold text-[#0F172A]">
                        Desktop Windows (.exe · v3.4)
                      </h3>
                    </div>
                    <p className="mt-2 text-xs leading-relaxed text-[#475569]">
                      Build otomatis tersedia di GitHub: tab <strong>Actions</strong> → <strong>Build Windows EXE</strong> → unduh artifact <span className="font-mono text-[11px]">FotoTiangStudio-Windows-EXE</span> (dukungan HEIC &amp; GUI desktop).
                    </p>
                  </div>

                  <div className="mt-4 flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={onDownloadPython}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F4C81] px-3.5 py-2 text-xs font-medium text-white transition-colors hover:bg-[#0B3A63] whitespace-nowrap shrink-0"
                    >
                      <Download className="h-3.5 w-3.5" />
                      Unduh .py (v3.4)
                    </button>
                    <button
                      type="button"
                      onClick={onGoToPython}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3.5 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
                    >
                      <FileCode2 className="h-3.5 w-3.5" />
                      Panduan Build .exe
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </div>
        ) : (
          <>
            {/* Unboxed summary metrics */}
            <div className="grid grid-cols-2 gap-4 rounded-xl border border-[#E2E8F0] bg-white px-5 py-4 sm:grid-cols-4">
              <div>
                <p className="text-xs text-[#64748B]">Total ID Terdeteksi</p>
                <p className="mt-1 font-mono text-2xl font-semibold text-[#0F172A] tabular-nums">
                  {stats.totalIds}
                </p>
              </div>
              <div>
                <p className="text-xs text-[#64748B]">Foto Cocok</p>
                <p className="mt-1 font-mono text-2xl font-semibold text-[#15803D] tabular-nums">
                  {stats.matched + stats.manual}
                  <span className="ml-1.5 text-xs font-normal text-[#64748B]">
                    / {stats.totalCells}
                  </span>
                </p>
              </div>
              <div>
                <p className="text-xs text-[#64748B]">Belum Ada Foto</p>
                <p className="mt-1 font-mono text-2xl font-semibold text-[#B45309] tabular-nums">
                  {stats.missing}
                </p>
              </div>
              <div>
                <p className="text-xs text-[#64748B]">Rumus Terlindungi</p>
                <p className="mt-1 font-mono text-2xl font-semibold text-[#0F4C81] tabular-nums">
                  {stats.formulas}
                </p>
              </div>
            </div>

            {/* Filter Toolbar */}
            <div className="flex flex-col gap-3 rounded-xl border border-[#E2E8F0] bg-white p-3 sm:flex-row sm:items-center sm:justify-between">
              <div className="flex flex-wrap items-center gap-1 rounded-lg bg-[#F1F5F9] p-1">
                {(
                  [
                    { id: 'all', label: 'Semua' },
                    { id: 'complete', label: 'Lengkap' },
                    { id: 'missing', label: 'Kurang Foto' },
                    { id: 'manual', label: 'Manual' },
                  ] as const
                ).map((item) => (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => setFilter(item.id)}
                    className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                      filter === item.id
                        ? 'bg-white text-[#0F172A] shadow-xs'
                        : 'text-[#64748B] hover:text-[#0F172A]'
                    }`}
                  >
                    {item.label}
                  </button>
                ))}
              </div>

              <div className="flex flex-1 items-center gap-2 sm:max-w-md sm:justify-end">
                {enabledSheets.length > 1 && (
                  <select
                    value={activeSheetFilter}
                    onChange={(e) => setActiveSheetFilter(e.target.value)}
                    className="rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-[#0F4C81] focus:outline-none"
                  >
                    <option value="ALL">Semua Sheet</option>
                    {enabledSheets.map((s) => (
                      <option key={s.name} value={s.name}>
                        {s.name}
                      </option>
                    ))}
                  </select>
                )}

                <div className="relative flex-1">
                  <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#94A3B8]" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Cari ID aset..."
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white py-1.5 pl-8 pr-3 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
                  />
                </div>
              </div>
            </div>

            {/* Preview Data Grid */}
            <div className="overflow-hidden rounded-xl border border-[#E2E8F0] bg-white">
              {filteredRows.length === 0 ? (
                <div className="flex flex-col items-center justify-center px-6 py-16 text-center">
                  <FileSpreadsheet className="h-8 w-8 text-[#CBD5E1]" />
                  <p className="mt-3 text-sm font-medium text-[#334155]">
                    {rows.length === 0
                      ? 'Tidak ada ID yang terdeteksi pada sheet aktif'
                      : 'Tidak ada baris sesuai filter saat ini'}
                  </p>
                  <p className="mt-1 max-w-md text-xs text-[#64748B]">
                    {rows.length === 0
                      ? 'Periksa Baris Mulai Data atau Kolom ID di tab Pemetaan Excel.'
                      : 'Ubah filter atau kata kunci pencarian untuk melihat data lainnya.'}
                  </p>
                  {rows.length === 0 && (
                    <button
                      type="button"
                      onClick={onGoToMapping}
                      className="mt-4 rounded-lg border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-medium text-[#0F172A] hover:bg-[#F1F5F9]"
                    >
                      Buka Pemetaan Excel
                    </button>
                  )}
                </div>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full border-collapse text-left">
                    <thead>
                      <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-[11px] font-semibold text-[#475569]">
                        <th className="sticky left-0 z-10 min-w-[180px] border-r border-[#E2E8F0] bg-[#F8FAFC] px-3.5 py-2.5">
                          ID Aset
                        </th>
                        {allDisplayColumns.map((cat) => (
                          <th key={cat} className="min-w-[144px] px-2.5 py-2.5">
                            {formatCategoryLabel(cat)}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#E2E8F0]">
                      {filteredRows.slice(0, 120).map((row) => (
                        <tr key={row.key} className="hover:bg-[#F8FAFC]/70">
                          <td className="sticky left-0 z-10 border-r border-[#E2E8F0] bg-white px-3.5 py-2.5 align-top">
                            <p className="font-mono text-xs font-semibold text-[#0F172A]">
                              {row.poleId}
                            </p>
                            <p className="mt-1 flex items-center gap-1.5 text-[11px] text-[#64748B]">
                              <span className="truncate max-w-[110px]">{row.sheetName}</span>
                              <span aria-hidden="true">·</span>
                              <span className="font-mono tabular-nums">Baris {row.row}</span>
                            </p>
                          </td>
                          {allDisplayColumns.map((cat) => {
                            const cell = row.cells[cat];
                            if (!cell) {
                              return (
                                <td key={cat} className="px-2.5 py-2.5 text-center text-[11px] text-[#CBD5E1]">
                                  —
                                </td>
                              );
                            }
                            const isOk = cell.source === 'auto' || cell.source === 'manual';
                            const isErr = cell.source === 'error';
                            return (
                              <td key={cat} className="px-2 py-2 align-top">
                                <button
                                  type="button"
                                  onClick={() => onInspectCell(cell)}
                                  title={`${cell.reason}${cell.photo ? ` — ${cell.photo.parentRel}/${cell.photo.name}` : ''}`}
                                  className={`group flex w-full flex-col overflow-hidden rounded-lg border text-left transition-colors ${
                                    cell.source === 'manual'
                                      ? 'border-[#93C5FD] bg-[#EFF6FF]/40 hover:border-[#0F4C81]'
                                      : isOk
                                      ? 'border-[#E2E8F0] bg-white hover:border-[#0F4C81]'
                                      : isErr
                                      ? 'border-[#FECACA] bg-[#FEF2F2]/60 hover:border-[#B91C1C]'
                                      : 'border-dashed border-[#FCD34D] bg-[#FFFBEB]/60 hover:border-[#B45309]'
                                  }`}
                                >
                                  <div className="flex h-20 w-full items-center justify-center overflow-hidden bg-[#F1F5F9]">
                                    {cell.photo?.objectUrl ? (
                                      <img
                                        src={cell.photo.objectUrl}
                                        alt={cell.photo.name}
                                        loading="lazy"
                                        className={`h-full w-full ${
                                          (cell.fitOverride ?? settings.fitMode) === 'STRETCH'
                                            ? 'object-fill'
                                            : (cell.fitOverride ?? settings.fitMode) === 'FILL'
                                            ? 'object-cover'
                                            : 'object-contain'
                                        }`}
                                      />
                                    ) : (
                                      <div className="flex flex-col items-center gap-0.5 text-[10px] text-[#94A3B8]">
                                        {isErr ? (
                                          <>
                                            <AlertCircle className="h-4 w-4 text-[#B91C1C]" />
                                            <span className="text-[#B91C1C]">HEIC</span>
                                          </>
                                        ) : (
                                          <>
                                            <Upload className="h-3.5 w-3.5 text-[#B45309]" />
                                            <span className="text-[#B45309]">Pilih foto</span>
                                          </>
                                        )}
                                      </div>
                                    )}
                                  </div>
                                  <div className="flex items-center justify-between gap-1 px-2 py-1 text-[10px]">
                                    <span
                                      className={`truncate font-medium ${
                                        cell.source === 'manual'
                                          ? 'text-[#0F4C81]'
                                          : isOk
                                          ? 'text-[#15803D]'
                                          : isErr
                                          ? 'text-[#B91C1C]'
                                          : 'text-[#B45309]'
                                      }`}
                                    >
                                      {cell.source === 'manual'
                                        ? 'Manual'
                                        : isOk
                                        ? cell.photo?.name
                                        : isErr
                                        ? 'Format HEIC'
                                        : 'Kosong'}
                                    </span>
                                    <span className="shrink-0 font-mono text-[#94A3B8]">
                                      {cell.colLetter}
                                    </span>
                                  </div>
                                </button>
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {filteredRows.length > 120 && (
                    <div className="border-t border-[#E2E8F0] bg-[#F8FAFC] px-4 py-2 text-xs text-[#64748B] tabular-nums">
                      Menampilkan 120 baris pertama dari {filteredRows.length} baris. Seluruh baris tetap akan diproses saat ekspor .xlsx.
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* Collapsible Log Console */}
            <div className="overflow-hidden rounded-xl border border-[#E2E8F0] bg-white">
              <button
                type="button"
                onClick={() => setShowLogs((prev) => !prev)}
                className="flex w-full items-center justify-between px-4 py-3 text-left text-xs font-medium text-[#334155] transition-colors hover:bg-[#F8FAFC]"
              >
                <span className="flex items-center gap-2">
                  <CheckCircle2 className="h-3.5 w-3.5 text-[#0F4C81]" />
                  Log Proses ({logs.length} entri)
                </span>
                {showLogs ? (
                  <ChevronUp className="h-4 w-4 text-[#64748B]" />
                ) : (
                  <ChevronDown className="h-4 w-4 text-[#64748B]" />
                )}
              </button>
              {showLogs && (
                <div className="max-h-56 overflow-y-auto border-t border-[#E2E8F0] bg-[#0F172A] p-3 font-mono text-[11px] leading-relaxed text-[#E2E8F0]">
                  {logs.length === 0 ? (
                    <p className="text-[#94A3B8]">Belum ada log proses.</p>
                  ) : (
                    logs.map((entry) => (
                      <div key={entry.id} className="flex gap-2">
                        <span className="shrink-0 text-[#64748B]">{entry.timestamp}</span>
                        <span
                          className={
                            entry.level === 'ERR'
                              ? 'text-[#F87171]'
                              : entry.level === 'MISS'
                              ? 'text-[#FBBF24]'
                              : entry.level === 'DONE'
                              ? 'text-[#4ADE80]'
                              : entry.level === 'MANUAL'
                              ? 'text-[#60A5FA]'
                              : 'text-[#CBD5E1]'
                          }
                        >
                          [{entry.level}] {entry.message}
                        </span>
                      </div>
                    ))
                  )}
                </div>
              )}
            </div>
          </>
        )}
      </main>
    </div>
  );
}
