import { useMemo, useState } from 'react';
import { Check, Copy, Download, FileCode2 } from 'lucide-react';
import type { AssetProfile, SheetConfig } from '../types/app';
import { generatePythonV3Script } from '../lib/pythonGenerator';
import { triggerDownload } from '../lib/excelEngine';

interface PythonScriptViewProps {
  profiles: AssetProfile[];
  sheets: SheetConfig[];
  excelFileName: string | null;
  onExportProfilesJson: () => void;
}

export function PythonScriptView({
  profiles,
  sheets,
  excelFileName,
  onExportProfilesJson,
}: PythonScriptViewProps) {
  const [copied, setCopied] = useState(false);
  const [copiedCmd, setCopiedCmd] = useState(false);

  const exeCommand =
    'pyinstaller --onefile --windowed --name "FotoTiangStudio" --collect-all pillow_heif foto_tiang_v3_4.py';

  const code = useMemo(
    () => generatePythonV3Script(profiles, sheets, excelFileName),
    [profiles, sheets, excelFileName]
  );

  const lineCount = useMemo(() => code.split('\n').length, [code]);

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(code);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      // Fallback
    }
  };

  const handleCopyExeCmd = async () => {
    try {
      await navigator.clipboard.writeText(exeCommand);
      setCopiedCmd(true);
      setTimeout(() => setCopiedCmd(false), 2000);
    } catch {
      // Fallback
    }
  };

  const handleDownloadPy = () => {
    const blob = new Blob([code], { type: 'text/x-python;charset=utf-8' });
    triggerDownload(blob, 'foto_tiang_v3_4.py');
  };

  return (
    <div className="space-y-5">
      {/* Intro & upgrade comparison */}
      <section className="rounded-xl border border-[#E2E8F0] bg-white p-5">
        <div className="flex flex-col gap-4 sm:flex-row sm:items-start sm:justify-between">
          <div>
            <h2 className="text-base font-semibold text-[#0F172A]">
              Skrip Python Desktop Final — foto_tiang_v3_4.py
            </h2>
            <p className="mt-1 max-w-[68ch] text-xs leading-relaxed text-[#475569]">
              Versi final dengan perlindungan rumus penuh (<span className="font-mono">data_only=False</span>), filter otomatis sheet <span className="font-mono">OPM ODC/ODP</span> (lewati <span className="font-mono">testcom</span>), pencocokan ID header + <span className="font-mono">INPUT/PORT</span>, serta ukuran foto presisi <strong>TwoCellAnchor</strong> (mode <strong>Pas Sel</strong>). Menyertakan{' '}
              <strong className="font-semibold text-[#0F172A]">{profiles.length} profil aset</strong>
              {excelFileName ? (
                <>
                  {' '}serta preset dari template{' '}
                  <span className="font-mono font-medium text-[#0F172A]">{excelFileName}</span>
                </>
              ) : null}
              .
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleCopy}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3.5 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
            >
              {copied ? (
                <>
                  <Check className="h-3.5 w-3.5 text-[#15803D]" />
                  Disalin
                </>
              ) : (
                <>
                  <Copy className="h-3.5 w-3.5" />
                  Salin Kode
                </>
              )}
            </button>
            <button
              type="button"
              onClick={onExportProfilesJson}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3.5 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              profil_aset.json
            </button>
            <button
              type="button"
              onClick={handleDownloadPy}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F4C81] px-4 py-2 text-xs font-medium text-white transition-colors hover:bg-[#0B3A63] whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Unduh .py
            </button>
          </div>
        </div>

        {/* Summary of upgrades */}
        <div className="mt-5 grid grid-cols-1 gap-4 border-t border-[#E2E8F0] pt-4 text-xs sm:grid-cols-3">
          <div>
            <h3 className="font-semibold text-[#0F172A]">Rumus Excel 100% Utuh</h3>
            <p className="mt-1 text-[#64748B]">
              Membaca hasil rumus secara read-only (<span className="font-mono">data_only=True</span>) lalu menyimpan hanya workbook asli (<span className="font-mono">data_only=False</span>). Seluruh rumus tidak berubah.
            </p>
          </div>
          <div>
            <h3 className="font-semibold text-[#0F172A]">Pas Sel &amp; TwoCellAnchor</h3>
            <p className="mt-1 text-[#64748B]">
              Koordinat sudut foto dikunci langsung ke batas kolom/sel Excel dengan rumus OOXML resmi; isi padding <span className="font-mono">0</span> untuk menempel penuh 100% tanpa celah.
            </p>
          </div>
          <div>
            <h3 className="font-semibold text-[#0F172A]">OPM ODC/ODP &amp; Multi-sheet</h3>
            <p className="mt-1 text-[#64748B]">
              Melewati sheet <span className="font-mono">testcom</span> otomatis, membaca ID di header atas kolom <span className="font-mono">Foto 1550</span>, mendukung HEIC, dan opsi audit CSV.
            </p>
          </div>
        </div>

        {/* Build EXE strip */}
        <div className="mt-4 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-xs font-semibold text-[#0F172A]">
                Cara Build Menjadi File .exe (Windows)
              </h3>
              <p className="mt-0.5 text-[11px] text-[#64748B]">
                Instal paket: <span className="font-mono text-[#334155]">pip install openpyxl pillow pillow-heif pyinstaller</span>
              </p>
            </div>
            <button
              type="button"
              onClick={handleCopyExeCmd}
              className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[11px] font-medium text-[#0F172A] hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
            >
              {copiedCmd ? (
                <>
                  <Check className="h-3 w-3 text-[#15803D]" />
                  Perintah Disalin
                </>
              ) : (
                <>
                  <Copy className="h-3 w-3" />
                  Salin Perintah EXE
                </>
              )}
            </button>
          </div>
          <pre className="mt-2 overflow-x-auto rounded-md bg-[#0F172A] px-3 py-2 font-mono text-[11px] text-sky-200">
            <code>{exeCommand}</code>
          </pre>
        </div>
      </section>

      {/* Code Viewer */}
      <section className="overflow-hidden rounded-xl border border-[#E2E8F0] bg-[#0F172A]">
        <div className="flex items-center justify-between border-b border-slate-800 px-4 py-2.5 text-xs text-slate-300">
          <span className="flex items-center gap-2 font-mono">
            <FileCode2 className="h-3.5 w-3.5 text-sky-400" />
            foto_tiang_v3_4.py
          </span>
          <span className="font-mono text-[11px] text-slate-400 tabular-nums">
            {lineCount} baris · siap build .exe
          </span>
        </div>
        <pre className="max-h-[560px] overflow-auto p-4 font-mono text-[11.5px] leading-relaxed text-slate-100">
          <code>{code}</code>
        </pre>
      </section>
    </div>
  );
}
