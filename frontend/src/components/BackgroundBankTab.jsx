import React, { useMemo, useState } from "react";
import { Image, Layers, Loader2, Check, Sparkles } from "lucide-react";

const BG_FILTERS = [
  { id: "all", label: "Tất cả (12)" },
  { id: "image", label: "Ảnh minh họa" },
  { id: "gradient", label: "Gradient" },
  { id: "business", label: "Doanh nghiệp" },
  { id: "education", label: "Giáo dục" },
  { id: "culture", label: "Văn hóa" },
];

export default function BackgroundBankTab({
  backgrounds = [],
  applying,
  onApplyBackground,
}) {
  const [filter, setFilter] = useState("all");
  const [selectedId, setSelectedId] = useState(
    backgrounds[0]?.id || "bg_img_heritage"
  );
  const [scope, setScope] = useState("all"); // current | all | range
  const [slideRange, setSlideRange] = useState("1, 3-5");

  const filtered = useMemo(() => {
    if (filter === "all") return backgrounds;
    if (filter === "image" || filter === "gradient") {
      return backgrounds.filter((b) => b.bg_type === filter);
    }
    return backgrounds.filter((b) => b.category === filter);
  }, [backgrounds, filter]);

  const currentBg =
    backgrounds.find((b) => b.id === selectedId) || backgrounds[0];

  const handleApply = () => {
    if (!currentBg) return;
    onApplyBackground({
      background_id: currentBg.id,
      scope,
      slide_range: scope === "range" ? slideRange.trim() : null,
    });
  };

  return (
    <div className="p-3 space-y-3 pb-6">
      <div className="rounded-xl border border-emerald-500/25 bg-gradient-to-br from-emerald-500/10 to-sky-500/10 p-2.5">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-emerald-300">
          <Image className="w-4 h-4" />
          <span>Ngân hàng Background theo Chủ đề Slide</span>
        </div>
        <p className="text-[11px] text-slate-300 mt-1 leading-relaxed">
          Chọn nền ảnh nghệ thuật hoặc nền chuyển sắc đồng bộ, áp dụng cho <strong>Slide hiện tại</strong>, <strong>Toàn bộ bài</strong> hoặc <strong>một số Slide chỉ định</strong>.
        </p>
      </div>

      {/* Bộ lọc Background */}
      <div className="flex items-center gap-1 overflow-x-auto pb-1">
        {BG_FILTERS.map((f) => (
          <button
            key={f.id}
            type="button"
            onClick={() => setFilter(f.id)}
            className={`shrink-0 px-2.5 py-1 rounded-full text-[10.5px] font-medium transition-colors ${
              filter === f.id
                ? "bg-emerald-500 text-slate-950 font-semibold"
                : "bg-slate-900 text-slate-400 border border-slate-800 hover:text-slate-200"
            }`}
          >
            {f.label}
          </button>
        ))}
      </div>

      {/* Lưới 2 cột các mẫu Background */}
      <div className="grid grid-cols-2 gap-2 max-h-[300px] overflow-y-auto pr-1">
        {filtered.map((bg) => {
          const active = bg.id === selectedId;
          return (
            <button
              key={bg.id}
              type="button"
              onClick={() => setSelectedId(bg.id)}
              className={`group text-left rounded-xl border p-1.5 transition-all ${
                active
                  ? "border-emerald-400 bg-slate-800/95 ring-1 ring-emerald-400/40"
                  : "border-slate-800 bg-slate-900/80 hover:border-slate-700"
              }`}
            >
              <div
                className="relative h-16 w-full rounded-lg overflow-hidden mb-1.5 border border-slate-700/60"
                style={{ background: bg.preview_css }}
              >
                {bg.bg_type === "image" && bg.image_file && (
                  <img
                    src={`/api/assets/images/${bg.image_file}`}
                    alt={bg.name}
                    className="h-full w-full object-cover"
                    loading="lazy"
                  />
                )}
                {active && (
                  <div className="absolute top-1 right-1 rounded-full bg-emerald-500 p-0.5 text-slate-950 shadow">
                    <Check className="w-3 h-3 stroke-[3]" />
                  </div>
                )}
                <span className="absolute bottom-1 left-1 rounded px-1 py-0.5 text-[9px] font-semibold bg-black/60 text-white backdrop-blur-sm">
                  {bg.bg_type === "image" ? "Ảnh HD" : "Gradient"}
                </span>
              </div>
              <div className="text-[11px] font-semibold text-white line-clamp-1">
                {bg.name}
              </div>
              <div className="text-[9.5px] text-slate-400 line-clamp-1 mt-0.5">
                {bg.suitable_for}
              </div>
            </button>
          );
        })}
      </div>

      {/* Phạm vi chèn Background */}
      <div className="rounded-xl border border-slate-800 bg-slate-900/90 p-2.5 space-y-2">
        <div className="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wider text-emerald-300">
          <Layers className="w-3.5 h-3.5" />
          Phạm vi áp dụng Nền
        </div>

        <div className="grid grid-cols-3 gap-1.5">
          {[
            { id: "current", label: "Slide hiện tại" },
            { id: "all", label: "Toàn bộ Slide" },
            { id: "range", label: "Chọn số Slide" },
          ].map((opt) => (
            <button
              key={opt.id}
              type="button"
              onClick={() => setScope(opt.id)}
              className={`rounded-lg border py-1.5 px-1 text-[10.5px] font-semibold text-center transition-all ${
                scope === opt.id
                  ? "border-emerald-400 bg-emerald-500/20 text-emerald-200"
                  : "border-slate-800 bg-slate-950 text-slate-400 hover:text-slate-200"
              }`}
            >
              {opt.label}
            </button>
          ))}
        </div>

        {scope === "range" && (
          <div className="space-y-1 pt-1">
            <label className="text-[10.5px] text-slate-300 block">
              Nhập số trang Slide cần chèn nền (VD: <code className="text-emerald-300">1, 3, 5</code> hoặc <code className="text-emerald-300">2-6</code>):
            </label>
            <input
              value={slideRange}
              onChange={(e) => setSlideRange(e.target.value)}
              placeholder="1, 3-5"
              className="w-full rounded-lg bg-slate-950 border border-slate-700 px-2.5 py-1.5 text-xs text-white font-mono focus:border-emerald-400 focus:outline-none"
            />
          </div>
        )}
      </div>

      <button
        type="button"
        disabled={applying || !currentBg}
        onClick={handleApply}
        className="w-full inline-flex items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-emerald-500 to-teal-500 hover:from-emerald-400 hover:to-teal-400 disabled:opacity-60 px-4 py-2.5 text-xs font-bold text-slate-950 shadow-lg shadow-emerald-500/20 transition-all"
      >
        {applying ? (
          <Loader2 className="w-4 h-4 animate-spin" />
        ) : (
          <Sparkles className="w-4 h-4" />
        )}
        {scope === "all"
          ? `Áp dụng "${currentBg?.name || ""}" cho Toàn bộ Slide`
          : scope === "range"
          ? `Áp dụng cho các Slide (${slideRange || "..."})`
          : `Áp dụng cho Slide hiện tại`}
      </button>
    </div>
  );
}
