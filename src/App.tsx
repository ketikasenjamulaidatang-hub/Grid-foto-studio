import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type ExcelJS from 'exceljs';
import { Download } from 'lucide-react';
import type {
  AppTab,
  AssetProfile,
  CellMatchResult,
  FitMode,
  IndexedPhoto,
  LogEntry,
  ProcessSettings,
  SheetConfig,
} from './types/app';
import {
  DEFAULT_PAD_PX,
  DEFAULT_PROFILES,
  loadSavedProfiles,
  saveProfiles,
} from './lib/defaultProfiles';
import { indexPhotoFiles } from './lib/matcher';
import {
  buildMatchMatrix,
  countIdsInSheet,
  exportWorkbookWithPhotos,
  generateSampleTemplateWorkbook,
  parseExcelWorkbook,
  triggerDownload,
} from './lib/excelEngine';
import { WorkspaceView } from './components/WorkspaceView';
import { MappingView } from './components/MappingView';
import { ProfilesView } from './components/ProfilesView';
import { PythonScriptView } from './components/PythonScriptView';
import { PhotoPickerModal } from './components/PhotoPickerModal';
import { OfflineIndicator, PWAInstallButton } from './components/PWAInstallButton';
import { generatePythonV3Script } from './lib/pythonGenerator';

const DEFAULT_SETTINGS: ProcessSettings = {
  mode: 'BATCH',
  matchMode: 'HEADER_CODE',
  manualIdsRaw: '',
  fitMode: 'STRETCH',
  quality: 72,
  maxKb: 90,
  padPx: DEFAULT_PAD_PX,
  dpiScale: 1.0,
  autoRotateExif: true,
  preserveUnmatched: true,
};

function nowStamp(): string {
  return new Date().toLocaleTimeString('id-ID', {
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  });
}

export default function App() {
  const [activeTab, setActiveTab] = useState<AppTab>('workspace');
  const [profiles, setProfiles] = useState<AssetProfile[]>(() => loadSavedProfiles());

  const [excelFileName, setExcelFileName] = useState<string | null>(null);
  const [excelBuffer, setExcelBuffer] = useState<ArrayBuffer | null>(null);
  const [workbook, setWorkbook] = useState<ExcelJS.Workbook | null>(null);
  const [sheets, setSheets] = useState<SheetConfig[]>([]);

  const [photos, setPhotos] = useState<IndexedPhoto[]>([]);
  const photosRef = useRef<IndexedPhoto[]>([]);
  photosRef.current = photos;

  const [settings, setSettings] = useState<ProcessSettings>(DEFAULT_SETTINGS);
  const [manualOverrides, setManualOverrides] = useState<
    Record<string, { photoId: string | null; fitOverride?: FitMode }>
  >({});

  const [logs, setLogs] = useState<LogEntry[]>([]);
  const [isExporting, setIsExporting] = useState(false);
  const [exportProgress, setExportProgress] = useState(0);
  const [exportStatus, setExportStatus] = useState('');

  const [inspectedCell, setInspectedCell] = useState<CellMatchResult | null>(null);
  const [toast, setToast] = useState<string | null>(null);

  const pushLog = useCallback((level: LogEntry['level'], message: string) => {
    setLogs((prev) => [
      ...prev.slice(-199),
      { id: `${Date.now()}_${Math.random()}`, level, message, timestamp: nowStamp() },
    ]);
  }, []);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    setTimeout(() => {
      setToast((curr) => (curr === msg ? null : curr));
    }, 3200);
  }, []);

  // Cleanup object URLs on unmount
  useEffect(() => {
    return () => {
      for (const p of photosRef.current) {
        if (p.objectUrl) URL.revokeObjectURL(p.objectUrl);
      }
    };
  }, []);

  const handleSaveProfiles = useCallback(
    (next: AssetProfile[]) => {
      setProfiles(next);
      saveProfiles(next);
    },
    []
  );

  const handleResetProfiles = useCallback(() => {
    setProfiles(DEFAULT_PROFILES);
    saveProfiles(DEFAULT_PROFILES);
    showToast('Profil aset dikembalikan ke default.');
  }, [showToast]);

  const handleUploadExcel = useCallback(
    async (file: File) => {
      try {
        const buffer = await file.arrayBuffer();
        const { workbook: wb, sheets: parsedSheets, totalFormulas } = await parseExcelWorkbook(
          buffer.slice(0),
          profiles
        );
        setExcelFileName(file.name);
        setExcelBuffer(buffer);
        setWorkbook(wb);
        setSheets(parsedSheets);
        setManualOverrides({});
        const activeCount = parsedSheets.filter((s) => s.enabled).length;
        const skippedTestcom = parsedSheets.filter((s) => s.isTestcom).length;
        const testcomNote =
          skippedTestcom > 0 ? `, ${skippedTestcom} sheet testcom dilewati` : '';
        pushLog(
          'INFO',
          `Template dimuat: ${file.name} (${activeCount}/${parsedSheets.length} sheet aktif${testcomNote}, ${totalFormulas} rumus Excel terlindungi)`
        );
        showToast(
          `Template dibaca: ${activeCount} sheet aktif${testcomNote}, ${totalFormulas} rumus aman.`
        );
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Gagal membaca file Excel';
        pushLog('ERR', msg);
        showToast(msg);
      }
    },
    [profiles, pushLog, showToast]
  );

  const handleClearExcel = useCallback(() => {
    setExcelFileName(null);
    setExcelBuffer(null);
    setWorkbook(null);
    setSheets([]);
    setManualOverrides({});
  }, []);

  const handleUploadPhotos = useCallback(
    (files: FileList | File[], append: boolean) => {
      const indexed = indexPhotoFiles(files);
      if (indexed.length === 0) {
        showToast('Tidak ditemukan file gambar yang didukung pada folder tersebut.');
        return;
      }
      setPhotos((prev) => {
        if (!append) {
          for (const p of prev) {
            if (p.objectUrl) URL.revokeObjectURL(p.objectUrl);
          }
          return indexed;
        }
        const existingKeys = new Set(prev.map((p) => `${p.parentRel}/${p.name}_${p.sizeBytes}`));
        const added = indexed.filter(
          (p) => !existingKeys.has(`${p.parentRel}/${p.name}_${p.sizeBytes}`)
        );
        return [...prev, ...added];
      });
      pushLog('INFO', `${indexed.length} foto terindeks dari folder lokal.`);
      showToast(`${indexed.length} foto siap dicocokkan.`);
    },
    [pushLog, showToast]
  );

  const handleClearPhotos = useCallback(() => {
    for (const p of photos) {
      if (p.objectUrl) URL.revokeObjectURL(p.objectUrl);
    }
    setPhotos([]);
    setManualOverrides({});
    pushLog('INFO', 'Daftar foto dibersihkan.');
  }, [photos, pushLog]);

  const handleToggleSheet = useCallback((sheetName: string) => {
    setSheets((prev) =>
      prev.map((s) => (s.name === sheetName ? { ...s, enabled: !s.enabled } : s))
    );
  }, []);

  const handleUpdateSheet = useCallback(
    (sheetName: string, updater: (prev: SheetConfig) => SheetConfig) => {
      setSheets((prev) =>
        prev.map((s) => {
          if (s.name !== sheetName) return s;
          const next = updater(s);
          if (workbook) {
            const ws = workbook.getWorksheet(sheetName);
            if (ws) {
              next.detectedIdCount = countIdsInSheet(ws, next.groups, next.startRow);
            }
          }
          return next;
        })
      );
    },
    [workbook]
  );

  const handleReapplyProfileCols = useCallback(
    (sheetName: string, profileKey: string) => {
      const prof = profiles.find((p) => p.key === profileKey);
      if (!prof) return;
      handleUpdateSheet(sheetName, (prev) => ({
        ...prev,
        profileKey: prof.key,
        groups: prev.groups.map((g, idx) =>
          idx === 0 ? { ...g, columns: { ...prof.defaultCols } } : g
        ),
      }));
    },
    [profiles, handleUpdateSheet]
  );

  const { rows, stats } = useMemo(() => {
    if (!workbook || sheets.length === 0) {
      return {
        rows: [],
        stats: { totalIds: 0, totalCells: 0, matched: 0, manual: 0, missing: 0, error: 0, formulas: 0 },
      };
    }
    return buildMatchMatrix(workbook, sheets, profiles, photos, settings, manualOverrides);
  }, [workbook, sheets, profiles, photos, settings, manualOverrides]);

  const handleExportExcel = useCallback(async () => {
    if (!excelBuffer || !excelFileName || rows.length === 0 || isExporting) return;
    setIsExporting(true);
    setExportProgress(2);
    setExportStatus('Menyiapkan file output Excel...');
    try {
      const result = await exportWorkbookWithPhotos(
        excelBuffer.slice(0),
        rows,
        sheets,
        settings,
        (pct, status) => {
          setExportProgress(pct);
          setExportStatus(status);
        }
      );
      const base = excelFileName.replace(/\.xlsx$/i, '');
      const outName = `${base}_output.xlsx`;
      triggerDownload(result.blob, outName);
      pushLog(
        'DONE',
        `Selesai -> ${outName} | Masuk: ${result.inserted} | Kosong: ${result.skipped} | Error: ${result.failed} | Rumus utuh: ${result.preservedFormulas}`
      );
      showToast(`Output ${outName} diunduh (${result.inserted} foto masuk, ${result.preservedFormulas} rumus utuh).`);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal mengekspor Excel';
      pushLog('ERR', msg);
      showToast(msg);
    } finally {
      setIsExporting(false);
    }
  }, [excelBuffer, excelFileName, rows, sheets, settings, isExporting, pushLog, showToast]);

  const handleDownloadSampleTemplate = useCallback(async () => {
    try {
      const blob = await generateSampleTemplateWorkbook();
      triggerDownload(blob, 'contoh_template_ftth.xlsx');
      showToast('Template contoh FTTH (.xlsx) diunduh.');
    } catch {
      showToast('Gagal membuat template contoh.');
    }
  }, [showToast]);

  const handleDownloadPython = useCallback(() => {
    const code = generatePythonV3Script(profiles, sheets, excelFileName);
    const blob = new Blob([code], { type: 'text/x-python;charset=utf-8' });
    triggerDownload(blob, 'foto_tiang_v3_4.py');
    showToast('Skrip Python foto_tiang_v3_4.py diunduh.');
  }, [profiles, sheets, excelFileName, showToast]);

  const handleExportProfilesJson = useCallback(() => {
    const asDict: Record<
      string,
      { default_sheet: string; keywords: Record<string, string[]>; default_cols: Record<string, string> }
    > = {};
    for (const p of profiles) {
      asDict[p.key] = {
        default_sheet: p.defaultSheet,
        keywords: p.keywords,
        default_cols: p.defaultCols,
      };
    }
    const blob = new Blob([JSON.stringify(asDict, null, 2)], {
      type: 'application/json;charset=utf-8',
    });
    triggerDownload(blob, 'profil_aset.json');
    showToast('profil_aset.json berhasil diunduh.');
  }, [profiles, showToast]);

  const handleImportProfilesJson = useCallback(
    async (file: File) => {
      try {
        const text = await file.text();
        const data = JSON.parse(text);
        if (typeof data !== 'object' || !data || Array.isArray(data)) {
          throw new Error('Format JSON harus berupa objek mapping profil aset.');
        }
        const imported: AssetProfile[] = Object.entries(data).map(([key, val]) => {
          const v = val as {
            default_sheet?: string;
            keywords?: Record<string, string[]>;
            default_cols?: Record<string, string>;
          };
          return {
            key,
            label: key,
            defaultSheet: v.default_sheet ?? `FOTO ${key}`,
            keywords: v.keywords ?? {},
            defaultCols: v.default_cols ?? {},
            isCustom: true,
          };
        });
        if (!imported.length) throw new Error('File JSON tidak berisi profil.');
        handleSaveProfiles(imported);
        showToast(`${imported.length} profil dimuat dari ${file.name}.`);
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Gagal membaca file JSON.');
      }
    },
    [handleSaveProfiles, showToast]
  );

  const navItems: Array<{ id: AppTab; label: string }> = [
    { id: 'workspace', label: 'Proses Foto' },
    { id: 'mapping', label: 'Pemetaan Excel' },
    { id: 'profiles', label: 'Profil Aset' },
    { id: 'python', label: 'Skrip Python' },
  ];

  const canTopExport = Boolean(excelFileName) && rows.length > 0 && !isExporting;

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-[#0F172A]">
      {/* Top Navigation Bar — clean 3-zone contract */}
      <header className="sticky top-0 z-30 border-b border-[#E2E8F0] bg-white/95 backdrop-blur-xs">
        <div className="mx-auto flex h-16 max-w-[1440px] items-center justify-between gap-6 px-4 sm:px-6 lg:px-8">
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              setActiveTab('workspace');
            }}
            className="font-display text-lg font-bold tracking-tight text-[#0F172A] whitespace-nowrap shrink-0"
          >
            GridFoto Studio
          </a>

          <nav className="flex items-center gap-1 sm:gap-5 overflow-x-auto">
            {navItems.map((item) => {
              const active = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setActiveTab(item.id)}
                  className={`border-b-2 py-5 text-xs sm:text-sm font-medium transition-colors whitespace-nowrap shrink-0 ${
                    active
                      ? 'border-[#0F4C81] text-[#0F172A]'
                      : 'border-transparent text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  {item.label}
                </button>
              );
            })}
          </nav>

          <div className="flex items-center gap-2 shrink-0">
            <PWAInstallButton />
            <button
              type="button"
              onClick={canTopExport ? handleExportExcel : handleDownloadSampleTemplate}
              disabled={isExporting}
              className="hidden sm:inline-flex items-center gap-1.5 rounded-lg bg-[#0F4C81] px-4 py-2 text-xs font-medium text-white transition-colors hover:bg-[#0B3A63] disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              {canTopExport ? 'Ekspor .xlsx' : 'Contoh .xlsx'}
            </button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <div className="mx-auto max-w-[1440px] px-4 py-6 sm:px-6 lg:px-8">
        {activeTab === 'workspace' && (
          <WorkspaceView
            excelFileName={excelFileName}
            sheets={sheets}
            photos={photos}
            settings={settings}
            rows={rows}
            stats={stats}
            logs={logs}
            isExporting={isExporting}
            exportProgress={exportProgress}
            exportStatus={exportStatus}
            onUploadExcel={handleUploadExcel}
            onClearExcel={handleClearExcel}
            onDownloadSampleTemplate={handleDownloadSampleTemplate}
            onUploadPhotos={handleUploadPhotos}
            onClearPhotos={handleClearPhotos}
            onToggleSheet={handleToggleSheet}
            onUpdateSettings={(partial) =>
              setSettings((prev) => ({ ...prev, ...partial }))
            }
            onExportExcel={handleExportExcel}
            onInspectCell={(cell) => setInspectedCell(cell)}
            onDownloadPython={handleDownloadPython}
            onGoToMapping={() => setActiveTab('mapping')}
            onGoToPython={() => setActiveTab('python')}
          />
        )}

        {activeTab === 'mapping' && (
          <MappingView
            excelFileName={excelFileName}
            sheets={sheets}
            profiles={profiles}
            onUploadExcel={handleUploadExcel}
            onUpdateSheet={handleUpdateSheet}
            onReapplyProfileCols={handleReapplyProfileCols}
          />
        )}

        {activeTab === 'profiles' && (
          <ProfilesView
            profiles={profiles}
            onSaveProfiles={handleSaveProfiles}
            onResetProfiles={handleResetProfiles}
            onExportJson={handleExportProfilesJson}
            onImportJson={handleImportProfilesJson}
          />
        )}

        {activeTab === 'python' && (
          <PythonScriptView
            profiles={profiles}
            sheets={sheets}
            excelFileName={excelFileName}
            onExportProfilesJson={handleExportProfilesJson}
          />
        )}
      </div>

      {/* Photo Picker Modal */}
      {inspectedCell && (
        <PhotoPickerModal
          cell={inspectedCell}
          photos={photos}
          defaultFit={settings.fitMode}
          onClose={() => setInspectedCell(null)}
          onSelectPhoto={(photoId, fitOverride) => {
            const key = `${inspectedCell.sheetName}::${inspectedCell.row}::${inspectedCell.category}::${inspectedCell.colLetter}`;
            setManualOverrides((prev) => ({
              ...prev,
              [key]: { photoId, fitOverride },
            }));
            pushLog(
              'MANUAL',
              `${inspectedCell.poleId} (${inspectedCell.colLetter}) diperbarui manual.`
            );
          }}
          onUploadSinglePhoto={(file) => {
            const indexed = indexPhotoFiles([file]);
            if (indexed.length === 0) {
              showToast('Format gambar tidak didukung.');
              return;
            }
            const added = indexed[0];
            setPhotos((prev) => [...prev, added]);
            const key = `${inspectedCell.sheetName}::${inspectedCell.row}::${inspectedCell.category}::${inspectedCell.colLetter}`;
            setManualOverrides((prev) => ({
              ...prev,
              [key]: { photoId: added.id, fitOverride: inspectedCell.fitOverride },
            }));
            pushLog(
              'MANUAL',
              `Foto pengganti ${added.name} dipasang untuk ${inspectedCell.poleId} (${inspectedCell.colLetter}).`
            );
            setInspectedCell(null);
          }}
          onResetOverride={() => {
            const key = `${inspectedCell.sheetName}::${inspectedCell.row}::${inspectedCell.category}::${inspectedCell.colLetter}`;
            setManualOverrides((prev) => {
              const next = { ...prev };
              delete next[key];
              return next;
            });
            setInspectedCell(null);
          }}
        />
      )}

      {/* Offline indicator */}
      <OfflineIndicator />

      {/* Subtle Toast */}
      {toast && (
        <div className="fixed bottom-5 right-5 z-50 rounded-lg bg-[#0F172A] px-4 py-2.5 text-xs font-medium text-white shadow-lg">
          {toast}
        </div>
      )}
    </div>
  );
}
