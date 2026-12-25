import { useState } from 'react';
import { FileSpreadsheet, Plus, Trash2, Upload } from 'lucide-react';
import type { AssetProfile, SheetConfig } from '../types/app';
import {
  colIndexToLetter,
  colLetterToIndex,
  formatCategoryLabel,
} from '../lib/defaultProfiles';

interface MappingViewProps {
  excelFileName: string | null;
  sheets: SheetConfig[];
  profiles: AssetProfile[];
  onUploadExcel: (file: File) => void;
  onUpdateSheet: (sheetName: string, updater: (prev: SheetConfig) => SheetConfig) => void;
  onReapplyProfileCols: (sheetName: string, profileKey: string) => void;
}

export function MappingView({
  excelFileName,
  sheets,
  profiles,
  onUploadExcel,
  onUpdateSheet,
  onReapplyProfileCols,
}: MappingViewProps) {
  const [selectedName, setSelectedName] = useState<string>(sheets[0]?.name ?? '');
  const [newCategoryName, setNewCategoryName] = useState<string>('');
  const [newCategoryCol, setNewCategoryCol] = useState<string>('F');

  const activeSheet =
    sheets.find((s) => s.name === selectedName) ?? sheets[0] ?? null;

  if (!excelFileName || !activeSheet) {
    return (
      <div className="rounded-xl border border-[#E2E8F0] bg-white px-6 py-16 text-center">
        <FileSpreadsheet className="mx-auto h-8 w-8 text-[#94A3B8]" />
        <h2 className="mt-3 text-base font-semibold text-[#0F172A]">
          Belum ada template Excel dimuat
        </h2>
        <p className="mx-auto mt-1 max-w-md text-xs text-[#64748B]">
          Unggah file <span className="font-mono">.xlsx</span> untuk melihat struktur baris, sel merge, dan mengatur pemetaan kolom ID serta foto tiap sheet.
        </p>
        <label className="mt-4 inline-flex cursor-pointer items-center gap-1.5 rounded-lg bg-[#0F4C81] px-4 py-2 text-xs font-medium text-white hover:bg-[#0B3A63]">
          <Upload className="h-3.5 w-3.5" />
          Pilih File Excel (.xlsx)
          <input
            type="file"
            accept=".xlsx"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onUploadExcel(f);
              e.target.value = '';
            }}
          />
        </label>
      </div>
    );
  }

  const colCount = activeSheet.previewRows[0]?.length ?? 6;
  const activeIdCols = new Set(activeSheet.groups.map((g) => g.idCol));
  const photoColMap = new Map<number, string>();
  for (const g of activeSheet.groups) {
    for (const [cat, letter] of Object.entries(g.columns)) {
      photoColMap.set(colLetterToIndex(letter), cat);
    }
  }

  return (
    <div className="grid grid-cols-1 gap-6 lg:grid-cols-[260px_1fr] lg:items-start">
      {/* Sheet list */}
      <aside className="rounded-xl border border-[#E2E8F0] bg-white p-3">
        <h2 className="px-2 text-xs font-semibold text-[#475569]">
          Daftar Sheet ({sheets.length})
        </h2>
        <div className="mt-2 space-y-1">
          {sheets.map((s) => {
            const isActive = s.name === activeSheet.name;
            return (
              <button
                key={s.name}
                type="button"
                onClick={() => setSelectedName(s.name)}
                className={`flex w-full items-center justify-between gap-2 rounded-lg px-2.5 py-2 text-left text-xs transition-colors ${
                  isActive
                    ? 'bg-[#EFF6FF] font-semibold text-[#0F4C81]'
                    : 'text-[#334155] hover:bg-[#F8FAFC]'
                }`}
              >
                <span className="truncate">{s.name}</span>
                <span className="shrink-0 font-mono text-[10px] text-[#64748B] tabular-nums">
                  {s.isTestcom && !s.enabled ? 'Skip' : s.enabled ? 'Aktif' : 'Off'}
                </span>
              </button>
            );
          })}
        </div>
      </aside>

      {/* Mapping editor + spreadsheet preview */}
      <div className="min-w-0 space-y-4">
        <section className="rounded-xl border border-[#E2E8F0] bg-white p-5">
          <div className="flex flex-wrap items-start justify-between gap-4 border-b border-[#E2E8F0] pb-4">
            <div>
              <h2 className="text-base font-semibold text-[#0F172A]">{activeSheet.name}</h2>
              <p className="mt-1 flex flex-wrap items-center gap-x-2 text-xs text-[#64748B] tabular-nums">
                <span>{activeSheet.maxRow} baris</span>
                <span aria-hidden="true">·</span>
                <span>{activeSheet.maxCol} kolom</span>
                <span aria-hidden="true">·</span>
                <span>{activeSheet.merges.length} sel merge</span>
                <span aria-hidden="true">·</span>
                <span className="font-medium text-[#15803D]">
                  {activeSheet.formulaCount} rumus aman
                </span>
                {activeSheet.isTestcom && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span className="font-medium text-[#B45309]">
                      Sheet testcom (otomatis dilewati)
                    </span>
                  </>
                )}
                {activeSheet.headerSlots.length > 0 && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span className="font-medium text-[#0F4C81]">
                      {activeSheet.headerSlots.length} slot blok header
                    </span>
                  </>
                )}
              </p>
            </div>
            <label className="flex cursor-pointer items-center gap-2 text-xs font-medium text-[#0F172A]">
              <input
                type="checkbox"
                checked={activeSheet.enabled}
                onChange={(e) =>
                  onUpdateSheet(activeSheet.name, (prev) => ({
                    ...prev,
                    enabled: e.target.checked,
                  }))
                }
                className="h-4 w-4 rounded border-[#CBD5E1] text-[#0F4C81] focus:ring-[#0F4C81]"
              />
              Sertakan sheet ini saat ekspor
            </label>
          </div>

          <div className="mt-4 grid grid-cols-1 gap-4 sm:grid-cols-3">
            <label className="block">
              <span className="text-xs font-medium text-[#475569]">Profil Aset</span>
              <select
                value={activeSheet.profileKey}
                onChange={(e) => onReapplyProfileCols(activeSheet.name, e.target.value)}
                className="mt-1 w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-xs text-[#0F172A] focus:border-[#0F4C81] focus:outline-none"
              >
                {profiles.map((p) => (
                  <option key={p.key} value={p.key}>
                    {p.label}
                  </option>
                ))}
              </select>
            </label>

            <label className="block">
              <span className="text-xs font-medium text-[#475569]">Baris Header</span>
              <input
                type="number"
                min={1}
                max={50}
                value={activeSheet.headerRow}
                onChange={(e) =>
                  onUpdateSheet(activeSheet.name, (prev) => ({
                    ...prev,
                    headerRow: Math.max(1, Number(e.target.value) || 1),
                  }))
                }
                className="mt-1 w-full rounded-lg border border-[#CBD5E1] px-3 py-2 font-mono text-xs tabular-nums text-[#0F172A] focus:border-[#0F4C81] focus:outline-none"
              />
            </label>

            <label className="block">
              <span className="text-xs font-medium text-[#475569]">Baris Mulai Data (ID)</span>
              <input
                type="number"
                min={1}
                max={100}
                value={activeSheet.startRow}
                onChange={(e) =>
                  onUpdateSheet(activeSheet.name, (prev) => ({
                    ...prev,
                    startRow: Math.max(1, Number(e.target.value) || 1),
                  }))
                }
                className="mt-1 w-full rounded-lg border border-[#CBD5E1] px-3 py-2 font-mono text-xs tabular-nums text-[#0F172A] focus:border-[#0F4C81] focus:outline-none"
              />
            </label>
          </div>

          {/* Column Groups */}
          <div className="mt-6 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="text-xs font-semibold text-[#0F172A]">
                Grup Kolom ID &amp; Slot Foto
              </h3>
              <button
                type="button"
                onClick={() =>
                  onUpdateSheet(activeSheet.name, (prev) => ({
                    ...prev,
                    groups: [
                      ...prev.groups,
                      {
                        id: `grp_${Date.now()}`,
                        idCol: 1,
                        columns: { label: 'B' },
                      },
                    ],
                  }))
                }
                className="inline-flex items-center gap-1 text-xs font-medium text-[#0F4C81] hover:underline"
              >
                <Plus className="h-3.5 w-3.5" />
                Tambah Grup Samping
              </button>
            </div>

            {activeSheet.groups.map((g, gIdx) => (
              <div
                key={g.id}
                className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-4"
              >
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="flex flex-wrap items-center gap-3">
                    <span className="text-xs font-semibold text-[#334155]">
                      Grup {gIdx + 1}
                    </span>
                    <label className="flex items-center gap-2 text-xs text-[#475569]">
                      Kolom ID:
                      <input
                        type="text"
                        maxLength={3}
                        value={colIndexToLetter(g.idCol)}
                        onChange={(e) => {
                          const val = e.target.value.toUpperCase().replace(/[^A-Z]/g, '');
                          if (!val) return;
                          onUpdateSheet(activeSheet.name, (prev) => ({
                            ...prev,
                            groups: prev.groups.map((grp) =>
                              grp.id === g.id ? { ...grp, idCol: colLetterToIndex(val) } : grp
                            ),
                          }));
                        }}
                        className="w-14 rounded-md border border-[#CBD5E1] bg-white px-2 py-1 text-center font-mono text-xs font-semibold uppercase text-[#0F172A] focus:border-[#0F4C81] focus:outline-none"
                      />
                    </label>
                    <label className="flex items-center gap-2 text-xs text-[#475569]">
                      Kolom Port (opsional):
                      <input
                        type="text"
                        maxLength={3}
                        placeholder="-"
                        value={g.portCol ? colIndexToLetter(g.portCol) : ''}
                        onChange={(e) => {
                          const val = e.target.value.toUpperCase().replace(/[^A-Z]/g, '');
                          onUpdateSheet(activeSheet.name, (prev) => ({
                            ...prev,
                            groups: prev.groups.map((grp) =>
                              grp.id === g.id
                                ? { ...grp, portCol: val ? colLetterToIndex(val) : undefined }
                                : grp
                            ),
                          }));
                        }}
                        className="w-14 rounded-md border border-[#CBD5E1] bg-white px-2 py-1 text-center font-mono text-xs font-semibold uppercase text-[#0F4C81] focus:border-[#0F4C81] focus:outline-none"
                      />
                    </label>
                    <label className="flex items-center gap-2 text-xs text-[#475569]">
                      ID Header ODC/ODP{g.headerAssetIdRef ? ` (${g.headerAssetIdRef})` : ''}:
                      <input
                        type="text"
                        placeholder="Dari kolom ID"
                        value={g.headerAssetId ?? ''}
                        onChange={(e) => {
                          const val = e.target.value;
                          onUpdateSheet(activeSheet.name, (prev) => ({
                            ...prev,
                            groups: prev.groups.map((grp) =>
                              grp.id === g.id
                                ? { ...grp, headerAssetId: val || undefined }
                                : grp
                            ),
                          }));
                        }}
                        className="w-44 rounded-md border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-medium text-[#0F4C81] placeholder:text-[#94A3B8] focus:border-[#0F4C81] focus:outline-none"
                      />
                    </label>
                  </div>
                  {activeSheet.groups.length > 1 && (
                    <button
                      type="button"
                      onClick={() =>
                        onUpdateSheet(activeSheet.name, (prev) => ({
                          ...prev,
                          groups: prev.groups.filter((grp) => grp.id !== g.id),
                        }))
                      }
                      className="inline-flex items-center gap-1 text-xs text-[#B91C1C] hover:underline"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      Hapus Grup
                    </button>
                  )}
                </div>

                <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-2 md:grid-cols-3">
                  {Object.entries(g.columns).map(([cat, colLetter]) => (
                    <div
                      key={cat}
                      className="flex items-center justify-between gap-2 rounded-md border border-[#E2E8F0] bg-white px-3 py-2"
                    >
                      <span className="truncate text-xs font-medium text-[#334155]">
                        {formatCategoryLabel(cat)}
                      </span>
                      <div className="flex items-center gap-1.5">
                        <input
                          type="text"
                          maxLength={3}
                          value={colLetter}
                          onChange={(e) => {
                            const val = e.target.value.toUpperCase().replace(/[^A-Z]/g, '');
                            onUpdateSheet(activeSheet.name, (prev) => ({
                              ...prev,
                              groups: prev.groups.map((grp) =>
                                grp.id === g.id
                                  ? { ...grp, columns: { ...grp.columns, [cat]: val || 'B' } }
                                  : grp
                              ),
                            }));
                          }}
                          className="w-12 rounded border border-[#CBD5E1] px-1.5 py-0.5 text-center font-mono text-xs font-semibold uppercase text-[#0F4C81] focus:border-[#0F4C81] focus:outline-none"
                        />
                        <button
                          type="button"
                          onClick={() =>
                            onUpdateSheet(activeSheet.name, (prev) => ({
                              ...prev,
                              groups: prev.groups.map((grp) => {
                                if (grp.id !== g.id) return grp;
                                const next = { ...grp.columns };
                                delete next[cat];
                                return { ...grp, columns: next };
                              }),
                            }))
                          }
                          className="text-[#94A3B8] hover:text-[#B91C1C]"
                          aria-label={`Hapus kolom ${cat}`}
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>

                {/* Add category row to first group */}
                <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-[#E2E8F0] pt-3">
                  <input
                    type="text"
                    placeholder="Kategori baru (mis. pondasi)"
                    value={newCategoryName}
                    onChange={(e) => setNewCategoryName(e.target.value)}
                    className="rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#0F4C81] focus:outline-none"
                  />
                  <input
                    type="text"
                    maxLength={3}
                    placeholder="Kolom"
                    value={newCategoryCol}
                    onChange={(e) =>
                      setNewCategoryCol(e.target.value.toUpperCase().replace(/[^A-Z]/g, ''))
                    }
                    className="w-16 rounded-md border border-[#CBD5E1] bg-white px-2 py-1 text-center font-mono text-xs uppercase text-[#0F172A] focus:border-[#0F4C81] focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      const cat = newCategoryName.trim().toLowerCase();
                      const col = newCategoryCol.trim().toUpperCase();
                      if (!cat || !col) return;
                      onUpdateSheet(activeSheet.name, (prev) => ({
                        ...prev,
                        groups: prev.groups.map((grp) =>
                          grp.id === g.id
                            ? { ...grp, columns: { ...grp.columns, [cat]: col } }
                            : grp
                        ),
                      }));
                      setNewCategoryName('');
                    }}
                    className="inline-flex items-center gap-1 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs font-medium text-[#0F172A] hover:bg-[#F1F5F9]"
                  >
                    <Plus className="h-3 w-3" />
                    Tambah Kolom
                  </button>
                </div>
              </div>
            ))}
          </div>
        </section>

        {/* Spreadsheet Structure Preview */}
        <section className="overflow-hidden rounded-xl border border-[#E2E8F0] bg-white">
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] px-5 py-3">
            <h3 className="text-xs font-semibold text-[#0F172A]">
              Cuplikan Isi Sheet (Baris 1–{activeSheet.previewRows.length})
            </h3>
            <p className="flex items-center gap-3 text-[11px] text-[#64748B]">
              <span>Kolom biru = ID</span>
              <span aria-hidden="true">·</span>
              <span>Kolom hijau = Slot foto</span>
              <span aria-hidden="true">·</span>
              <span>Baris bergaris tebal = Mulai data ({activeSheet.startRow})</span>
            </p>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-[11px]">
              <thead>
                <tr className="bg-[#F8FAFC] font-mono text-[#64748B]">
                  <th className="w-10 border-b border-r border-[#E2E8F0] px-2 py-1.5 text-center">
                    #
                  </th>
                  {Array.from({ length: colCount }, (_, i) => {
                    const colIdx = i + 1;
                    const isId = activeIdCols.has(colIdx);
                    const cat = photoColMap.get(colIdx);
                    return (
                      <th
                        key={colIdx}
                        className={`min-w-[96px] border-b border-r border-[#E2E8F0] px-2 py-1.5 text-center font-semibold ${
                          isId
                            ? 'bg-[#EFF6FF] text-[#0F4C81]'
                            : cat
                            ? 'bg-[#F0FDF4] text-[#15803D]'
                            : 'text-[#64748B]'
                        }`}
                      >
                        {colIndexToLetter(colIdx)}
                        {isId ? ' (ID)' : cat ? ` (${cat})` : ''}
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {activeSheet.previewRows.map((rowCells, rIdx) => {
                  const rowNum = rIdx + 1;
                  const isStartRow = rowNum === activeSheet.startRow;
                  const isHdrRow = rowNum === activeSheet.headerRow;
                  return (
                    <tr
                      key={rowNum}
                      className={`${
                        isStartRow
                          ? 'border-t-2 border-t-[#0F4C81]'
                          : isHdrRow
                          ? 'bg-[#F8FAFC] font-medium'
                          : ''
                      }`}
                    >
                      <td className="border-b border-r border-[#E2E8F0] bg-[#F8FAFC] px-2 py-1.5 text-center font-mono text-[#64748B] tabular-nums">
                        {rowNum}
                      </td>
                      {rowCells.map((cell, cIdx) => (
                        <td
                          key={cIdx}
                          title={
                            cell.isFormula
                              ? `Sel Rumus (terlindungi): ${cell.value}`
                              : cell.mergeRef
                              ? `Merge ${cell.mergeRef}: ${cell.value}`
                              : cell.value
                          }
                          className={`max-w-[140px] truncate border-b border-r border-[#E2E8F0] px-2 py-1.5 ${
                            cell.isFormula ? 'bg-[#F0FDF4]/60 text-[#166534]' : 'text-[#334155]'
                          }`}
                        >
                          {cell.isFormula && (
                            <span className="mr-1 font-mono text-[9.5px] font-semibold text-[#15803D]">
                              fx
                            </span>
                          )}
                          {cell.value || (
                            <span className="text-[#CBD5E1]">
                              {cell.mergeRef ? `[merge]` : ''}
                            </span>
                          )}
                        </td>
                      ))}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </section>
      </div>
    </div>
  );
}
