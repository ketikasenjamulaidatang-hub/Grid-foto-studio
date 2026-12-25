import { useState } from 'react';
import { Download, Plus, RotateCcw, Trash2, Upload } from 'lucide-react';
import type { AssetProfile } from '../types/app';
import { formatCategoryLabel } from '../lib/defaultProfiles';

interface ProfilesViewProps {
  profiles: AssetProfile[];
  onSaveProfiles: (next: AssetProfile[]) => void;
  onResetProfiles: () => void;
  onExportJson: () => void;
  onImportJson: (file: File) => void;
}

export function ProfilesView({
  profiles,
  onSaveProfiles,
  onResetProfiles,
  onExportJson,
  onImportJson,
}: ProfilesViewProps) {
  const [selectedKey, setSelectedKey] = useState<string>(profiles[0]?.key ?? '');
  const [newProfileKey, setNewProfileKey] = useState('');
  const [newCatName, setNewCatName] = useState('');
  const [newCatCol, setNewCatCol] = useState('F');

  const active =
    profiles.find((p) => p.key === selectedKey) ?? profiles[0] ?? null;

  const updateActive = (updater: (prev: AssetProfile) => AssetProfile) => {
    if (!active) return;
    onSaveProfiles(profiles.map((p) => (p.key === active.key ? updater(p) : p)));
  };

  const handleAddProfile = () => {
    const key = newProfileKey.trim().toUpperCase();
    if (!key) return;
    if (profiles.some((p) => p.key.toLowerCase() === key.toLowerCase())) return;
    const created: AssetProfile = {
      key,
      label: key,
      defaultSheet: `FOTO ${key}`,
      keywords: {
        aksesoris: ['aksesoris', 'acc', 'dalam'],
        label: ['label', 'qr', 'barcode'],
        full: ['full', 'keseluruhan', 'lokasi'],
      },
      defaultCols: {
        aksesoris: 'B',
        label: 'C',
        full: 'D',
      },
      isCustom: true,
    };
    onSaveProfiles([...profiles, created]);
    setSelectedKey(created.key);
    setNewProfileKey('');
  };

  const handleDeleteProfile = (key: string) => {
    if (profiles.length <= 1) return;
    const next = profiles.filter((p) => p.key !== key);
    onSaveProfiles(next);
    setSelectedKey(next[0]?.key ?? '');
  };

  return (
    <div className="grid grid-cols-1 gap-6 lg:grid-cols-[280px_1fr] lg:items-start">
      {/* Sidebar list */}
      <aside className="space-y-4 rounded-xl border border-[#E2E8F0] bg-white p-4">
        <div className="flex items-center justify-between">
          <h2 className="text-xs font-semibold text-[#475569]">
            Profil Aset ({profiles.length})
          </h2>
          <button
            type="button"
            onClick={onResetProfiles}
            className="inline-flex items-center gap-1 text-[11px] font-medium text-[#64748B] hover:text-[#0F172A]"
            title="Kembalikan ke profil default"
          >
            <RotateCcw className="h-3 w-3" />
            Reset
          </button>
        </div>

        <div className="space-y-1">
          {profiles.map((p) => {
            const isActive = active?.key === p.key;
            return (
              <button
                key={p.key}
                type="button"
                onClick={() => setSelectedKey(p.key)}
                className={`flex w-full items-center justify-between gap-2 rounded-lg px-2.5 py-2 text-left text-xs transition-colors ${
                  isActive
                    ? 'bg-[#EFF6FF] font-semibold text-[#0F4C81]'
                    : 'text-[#334155] hover:bg-[#F8FAFC]'
                }`}
              >
                <span className="truncate">{p.label}</span>
                <span className="shrink-0 font-mono text-[10px] text-[#64748B]">
                  {Object.keys(p.defaultCols).length} kol
                </span>
              </button>
            );
          })}
        </div>

        {/* Add profile */}
        <div className="border-t border-[#E2E8F0] pt-3">
          <label className="text-[11px] font-medium text-[#475569]">
            Tambah Profil Baru
          </label>
          <div className="mt-1.5 flex gap-1.5">
            <input
              type="text"
              value={newProfileKey}
              onChange={(e) => setNewProfileKey(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') handleAddProfile();
              }}
              placeholder="Mis. TIANG 11m"
              className="min-w-0 flex-1 rounded-lg border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#0F4C81] focus:outline-none"
            />
            <button
              type="button"
              onClick={handleAddProfile}
              className="inline-flex shrink-0 items-center justify-center rounded-lg bg-[#0F4C81] px-2.5 py-1.5 text-white hover:bg-[#0B3A63]"
              aria-label="Tambah profil"
            >
              <Plus className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>

        {/* JSON Import / Export */}
        <div className="flex gap-2 border-t border-[#E2E8F0] pt-3">
          <button
            type="button"
            onClick={onExportJson}
            className="flex flex-1 items-center justify-center gap-1 rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[11px] font-medium text-[#0F172A] hover:bg-[#F1F5F9]"
          >
            <Download className="h-3 w-3" />
            Ekspor JSON
          </button>
          <label className="flex flex-1 cursor-pointer items-center justify-center gap-1 rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[11px] font-medium text-[#0F172A] hover:bg-[#F1F5F9]">
            <Upload className="h-3 w-3" />
            Impor JSON
            <input
              type="file"
              accept=".json"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) onImportJson(f);
                e.target.value = '';
              }}
            />
          </label>
        </div>
      </aside>

      {/* Active profile editor */}
      {active && (
        <section className="space-y-5 rounded-xl border border-[#E2E8F0] bg-white p-5">
          <div className="flex flex-wrap items-start justify-between gap-4 border-b border-[#E2E8F0] pb-4">
            <div>
              <h2 className="text-base font-semibold text-[#0F172A]">{active.label}</h2>
              <p className="mt-1 text-xs text-[#64748B]">
                Perubahan otomatis tersimpan di browser dan ikut dimasukkan ke dalam Skrip Python v3.0 serta file <span className="font-mono">profil_aset.json</span>.
              </p>
            </div>
            {profiles.length > 1 && (
              <button
                type="button"
                onClick={() => handleDeleteProfile(active.key)}
                className="inline-flex items-center gap-1 text-xs font-medium text-[#B91C1C] hover:underline"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Hapus Profil
              </button>
            )}
          </div>

          <label className="block max-w-sm">
            <span className="text-xs font-medium text-[#475569]">
              Nama Sheet Default (untuk pencocokan otomatis)
            </span>
            <input
              type="text"
              value={active.defaultSheet}
              onChange={(e) =>
                updateActive((prev) => ({ ...prev, defaultSheet: e.target.value }))
              }
              className="mt-1 w-full rounded-lg border border-[#CBD5E1] px-3 py-2 text-xs text-[#0F172A] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
            />
          </label>

          {/* Categories & Keywords */}
          <div className="space-y-3">
            <h3 className="text-xs font-semibold text-[#0F172A]">
              Kata Kunci &amp; Kolom Default per Kategori
            </h3>

            {Object.keys(active.keywords).map((cat) => {
              const kwList = active.keywords[cat] ?? [];
              const colLetter = active.defaultCols[cat] ?? '';
              return (
                <div
                  key={cat}
                  className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-3">
                      <span className="text-xs font-semibold text-[#0F172A]">
                        {formatCategoryLabel(cat)}
                      </span>
                      <label className="flex items-center gap-1.5 text-[11px] text-[#475569]">
                        Kolom default:
                        <input
                          type="text"
                          maxLength={3}
                          value={colLetter}
                          placeholder="-"
                          onChange={(e) => {
                            const val = e.target.value.toUpperCase().replace(/[^A-Z]/g, '');
                            updateActive((prev) => {
                              const nextCols = { ...prev.defaultCols };
                              if (val) nextCols[cat] = val;
                              else delete nextCols[cat];
                              return { ...prev, defaultCols: nextCols };
                            });
                          }}
                          className="w-12 rounded border border-[#CBD5E1] bg-white px-1.5 py-0.5 text-center font-mono text-xs font-semibold uppercase text-[#0F4C81] focus:border-[#0F4C81] focus:outline-none"
                        />
                      </label>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        updateActive((prev) => {
                          const nextKw = { ...prev.keywords };
                          const nextCols = { ...prev.defaultCols };
                          delete nextKw[cat];
                          delete nextCols[cat];
                          return { ...prev, keywords: nextKw, defaultCols: nextCols };
                        })
                      }
                      className="text-[#94A3B8] hover:text-[#B91C1C]"
                      aria-label={`Hapus kategori ${cat}`}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>

                  <label className="mt-2.5 block">
                    <span className="text-[11px] text-[#64748B]">
                      Kata kunci nama file/folder (pisahkan dengan koma):
                    </span>
                    <input
                      type="text"
                      value={kwList.join(', ')}
                      onChange={(e) => {
                        const parsed = e.target.value
                          .split(',')
                          .map((s) => s.trim())
                          .filter((s) => s.length > 0);
                        updateActive((prev) => ({
                          ...prev,
                          keywords: { ...prev.keywords, [cat]: parsed },
                        }));
                      }}
                      className="mt-1 w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-mono text-xs text-[#0F172A] focus:border-[#0F4C81] focus:outline-none focus:ring-2 focus:ring-[#0F4C81]/15"
                    />
                  </label>
                </div>
              );
            })}

            {/* Add new category */}
            <div className="flex flex-wrap items-center gap-2 rounded-lg border border-dashed border-[#CBD5E1] bg-white p-3">
              <input
                type="text"
                placeholder="Nama kategori baru (mis. kabel)"
                value={newCatName}
                onChange={(e) => setNewCatName(e.target.value)}
                className="flex-1 min-w-[160px] rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#0F4C81] focus:outline-none"
              />
              <input
                type="text"
                maxLength={3}
                placeholder="Kolom"
                value={newCatCol}
                onChange={(e) =>
                  setNewCatCol(e.target.value.toUpperCase().replace(/[^A-Z]/g, ''))
                }
                className="w-16 rounded-md border border-[#CBD5E1] px-2 py-1.5 text-center font-mono text-xs uppercase text-[#0F172A] focus:border-[#0F4C81] focus:outline-none"
              />
              <button
                type="button"
                onClick={() => {
                  const cat = newCatName.trim().toLowerCase();
                  if (!cat) return;
                  const col = newCatCol.trim().toUpperCase();
                  updateActive((prev) => ({
                    ...prev,
                    keywords: { ...prev.keywords, [cat]: [cat] },
                    defaultCols: col
                      ? { ...prev.defaultCols, [cat]: col }
                      : prev.defaultCols,
                  }));
                  setNewCatName('');
                }}
                className="inline-flex items-center gap-1 rounded-md bg-[#0F4C81] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#0B3A63]"
              >
                <Plus className="h-3.5 w-3.5" />
                Tambah Kategori
              </button>
            </div>
          </div>
        </section>
      )}
    </div>
  );
}
