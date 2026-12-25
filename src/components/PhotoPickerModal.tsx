import { useMemo, useRef, useState } from 'react';
import { Image as ImageIcon, Search, Trash2, Upload, X, Check } from 'lucide-react';
import type { CellMatchResult, FitMode, IndexedPhoto } from '../types/app';
import { formatCategoryLabel } from '../lib/defaultProfiles';

interface PhotoPickerModalProps {
  cell: CellMatchResult;
  photos: IndexedPhoto[];
  defaultFit: FitMode;
  onClose: () => void;
  onSelectPhoto: (photoId: string | null, fitOverride?: FitMode) => void;
  onUploadSinglePhoto: (file: File) => void;
  onResetOverride: () => void;
}

export function PhotoPickerModal({
  cell,
  photos,
  defaultFit,
  onClose,
  onSelectPhoto,
  onUploadSinglePhoto,
  onResetOverride,
}: PhotoPickerModalProps) {
  const [query, setQuery] = useState(cell.poleId);
  const [fitChoice, setFitChoice] = useState<FitMode>(cell.fitOverride ?? defaultFit);
  const fileRef = useRef<HTMLInputElement>(null);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    const list = q
      ? photos.filter(
          (p) =>
            p.name.toLowerCase().includes(q) ||
            p.parentRel.toLowerCase().includes(q)
        )
      : photos;
    return list.slice(0, 60);
  }, [photos, query]);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[2px]"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
    >
      <div
        className="flex max-h-[88vh] w-full max-w-3xl flex-col overflow-hidden rounded-xl border border-[#E2E8F0] bg-white shadow-xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-start justify-between gap-4 border-b border-[#E2E8F0] px-5 py-4">
          <div className="min-w-0">
            <h3 className="text-base font-semibold text-[#0F172A]">
              {cell.poleId} — {formatCategoryLabel(cell.category)}
            </h3>
            <p className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-[#64748B]">
              <span>Sheet {cell.sheetName}</span>
              <span aria-hidden="true">·</span>
              <span className="font-mono tabular-nums">
                Sel {cell.box.anchorCell}
                {cell.box.mergeRef ? ` (merge ${cell.box.mergeRef})` : ''}
              </span>
              <span aria-hidden="true">·</span>
              <span className="font-mono tabular-nums">
                {cell.box.boxW}×{cell.box.boxH} px
              </span>
              <span aria-hidden="true">·</span>
              <span>{cell.reason}</span>
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="shrink-0 rounded-lg p-1.5 text-[#64748B] transition-colors hover:bg-[#F1F5F9] hover:text-[#0F172A]"
            aria-label="Tutup dialog"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Current photo & controls */}
        <div className="flex flex-col gap-4 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-4 sm:flex-row sm:items-center">
          <div className="flex h-28 w-36 shrink-0 items-center justify-center overflow-hidden rounded-lg border border-[#E2E8F0] bg-white">
            {cell.photo?.objectUrl ? (
              <img
                src={cell.photo.objectUrl}
                alt={cell.photo.name}
                className={`h-full w-full ${
                  fitChoice === 'STRETCH'
                    ? 'object-fill'
                    : fitChoice === 'FILL'
                    ? 'object-cover'
                    : 'object-contain'
                }`}
              />
            ) : (
              <div className="flex flex-col items-center gap-1 text-[#94A3B8]">
                <ImageIcon className="h-5 w-5" />
                <span className="text-[11px]">
                  {cell.photo?.isHeic ? 'Format HEIC' : 'Belum ada foto'}
                </span>
              </div>
            )}
          </div>

          <div className="min-w-0 flex-1 space-y-2.5">
            <div className="text-xs text-[#475569]">
              {cell.photo ? (
                <>
                  <p className="truncate font-medium text-[#0F172A]">{cell.photo.name}</p>
                  <p className="mt-0.5 truncate font-mono text-[11px] text-[#64748B]">
                    {cell.photo.parentRel} · {(cell.photo.sizeBytes / 1024).toFixed(0)} KB
                  </p>
                </>
              ) : (
                <p className="text-[#64748B]">
                  Pilih foto dari daftar di bawah atau unggah satu file pengganti langsung.
                </p>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-1 rounded-lg border border-[#E2E8F0] bg-white p-0.5">
                <button
                  type="button"
                  onClick={() => {
                    setFitChoice('STRETCH');
                    if (cell.photo) onSelectPhoto(cell.photo.id, 'STRETCH');
                  }}
                  className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                    fitChoice === 'STRETCH'
                      ? 'bg-[#0F4C81] text-white'
                      : 'text-[#475569] hover:text-[#0F172A]'
                  }`}
                >
                  Pas Sel
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setFitChoice('FIT');
                    if (cell.photo) onSelectPhoto(cell.photo.id, 'FIT');
                  }}
                  className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                    fitChoice === 'FIT'
                      ? 'bg-[#0F4C81] text-white'
                      : 'text-[#475569] hover:text-[#0F172A]'
                  }`}
                >
                  Fit Utuh
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setFitChoice('FILL');
                    if (cell.photo) onSelectPhoto(cell.photo.id, 'FILL');
                  }}
                  className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                    fitChoice === 'FILL'
                      ? 'bg-[#0F4C81] text-white'
                      : 'text-[#475569] hover:text-[#0F172A]'
                  }`}
                >
                  Fill / Crop
                </button>
              </div>

              <input
                ref={fileRef}
                type="file"
                accept="image/*,.heic,.heif,.jfif,.bmp"
                className="hidden"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  if (file) onUploadSinglePhoto(file);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#0F172A] transition-colors hover:bg-[#F1F5F9] whitespace-nowrap shrink-0"
              >
                <Upload className="h-3.5 w-3.5" />
                Unggah Foto
              </button>

              {cell.photo && (
                <button
                  type="button"
                  onClick={() => onSelectPhoto(null, fitChoice)}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-[#FECACA] bg-white px-3 py-1.5 text-xs font-medium text-[#B91C1C] transition-colors hover:bg-[#FEF2F2] whitespace-nowrap shrink-0"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  Kosongkan
                </button>
              )}

              {cell.source === 'manual' && (
                <button
                  type="button"
                  onClick={onResetOverride}
                  className="text-xs font-medium text-[#0F4C81] hover:underline whitespace-nowrap shrink-0"
                >
                  Kembali ke Otomatis
                </button>
              )}
            </div>
          </div>
        </div>

        {/* Searchable photo gallery */}
        <div className="flex items-center justify-between gap-3 border-b border-[#E2E8F0] px-5 py-3">
          <div className="relative flex-1">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#94A3B8]" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Cari nama file atau subfolder foto..."
              className="w-full rounded-lg border border-[#CBD5E1] bg-white py-1.5 pl-8 pr-3 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
            />
          </div>
          {query && (
            <button
              type="button"
              onClick={() => setQuery('')}
              className="text-xs font-medium text-[#475569] hover:text-[#0F172A] whitespace-nowrap shrink-0"
            >
              Tampilkan Semua
            </button>
          )}
          <span className="text-xs text-[#64748B] tabular-nums whitespace-nowrap shrink-0">
            {filtered.length} / {photos.length} foto
          </span>
        </div>

        <div className="flex-1 overflow-y-auto p-5">
          {filtered.length === 0 ? (
            <div className="flex flex-col items-center justify-center py-12 text-center">
              <ImageIcon className="h-8 w-8 text-[#CBD5E1]" />
              <p className="mt-2 text-sm font-medium text-[#475569]">
                Tidak ada foto yang cocok dengan pencarian
              </p>
              <p className="mt-1 text-xs text-[#64748B]">
                Coba hapus kata kunci atau unggah satu foto pengganti di atas.
              </p>
            </div>
          ) : (
            <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 md:grid-cols-4">
              {filtered.map((p) => {
                const isSelected = cell.photo?.id === p.id;
                return (
                  <button
                    key={p.id}
                    type="button"
                    onClick={() => {
                      onSelectPhoto(p.id, fitChoice);
                      onClose();
                    }}
                    className={`group flex flex-col overflow-hidden rounded-lg border text-left transition-all ${
                      isSelected
                        ? 'border-[#0F4C81] ring-2 ring-[#0F4C81]/20'
                        : 'border-[#E2E8F0] hover:border-[#0F4C81]/60'
                    }`}
                  >
                    <div className="relative flex aspect-[4/3] w-full items-center justify-center bg-[#F1F5F9]">
                      {p.objectUrl ? (
                        <img
                          src={p.objectUrl}
                          alt={p.name}
                          loading="lazy"
                          className="h-full w-full object-cover"
                        />
                      ) : (
                        <span className="font-mono text-[11px] text-[#64748B]">
                          {p.ext.toUpperCase()}
                        </span>
                      )}
                      {isSelected && (
                        <span className="absolute right-1.5 top-1.5 flex h-5 w-5 items-center justify-center rounded-full bg-[#0F4C81] text-white">
                          <Check className="h-3 w-3" />
                        </span>
                      )}
                    </div>
                    <div className="p-2">
                      <p className="truncate text-[11px] font-medium text-[#0F172A]">
                        {p.name}
                      </p>
                      <p className="truncate font-mono text-[10px] text-[#64748B]">
                        {p.parentRel}
                      </p>
                    </div>
                  </button>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
