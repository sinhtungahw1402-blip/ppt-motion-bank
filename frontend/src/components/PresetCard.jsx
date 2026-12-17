import React, { useState } from "react";
import { motion } from "framer-motion";
import { Play, Layers, Sparkles, Wand2 } from "lucide-react";

const CATEGORY_BADGE = {
  morph: { label: "Morph", cls: "bg-violet-500/20 text-violet-300 border-violet-500/30" },
  morph_text: { label: "Morph Chữ", cls: "bg-fuchsia-500/20 text-fuchsia-300 border-fuchsia-500/30" },
  entrance: { label: "Xuất hiện", cls: "bg-sky-500/20 text-sky-300 border-sky-500/30" },
  emphasis: { label: "Nhấn mạnh", cls: "bg-amber-500/20 text-amber-300 border-amber-500/30" },
  exit: { label: "Biến mất", cls: "bg-rose-500/20 text-rose-300 border-rose-500/30" },
  transition: { label: "Chuyển cảnh", cls: "bg-cyan-500/20 text-cyan-300 border-cyan-500/30" },
  custom: { label: "Của tôi", cls: "bg-emerald-500/20 text-emerald-300 border-emerald-500/30" },
};

export default function PresetCard({ preset, isSelected, onSelect }) {
  const [playKey, setPlayKey] = useState(0);

  const preview = preset.preview || {};
  const initial = preview.initial || { opacity: 0, y: 12 };
  const animate = preview.animate || { opacity: 1, y: 0 };
  const transition = preview.transition || { duration: 0.6, ease: "easeOut" };

  const badge =
    preset.engine_type === "bundle"
      ? { label: "Chùm mẫu", cls: "bg-teal-500/20 text-teal-300 border-teal-500/30" }
      : CATEGORY_BADGE[preset.category] || CATEGORY_BADGE.custom;

  const isTextMorph = preset.category === "morph_text";

  const triggerReplay = (e) => {
    if (e) e.stopPropagation();
    setPlayKey((k) => k + 1);
  };

  return (
    <div
      onClick={() => onSelect(preset)}
      onMouseEnter={() => setPlayKey((k) => k + 1)}
      className={`group relative flex flex-col rounded-xl border p-2.5 cursor-pointer transition-all ${
        isSelected
          ? "border-sky-400 bg-slate-800/90 shadow-lg shadow-sky-500/15 ring-1 ring-sky-400/40"
          : "border-slate-800 bg-slate-900/80 hover:border-slate-700 hover:bg-slate-800/60"
      }`}
    >
      {/* Mini Live Preview Stage */}
      <div className="relative h-16 w-full overflow-hidden rounded-lg bg-slate-950/90 border border-slate-800/80 flex items-center justify-center mb-2">
        <div
          className="absolute inset-0 opacity-20"
          style={{
            backgroundImage:
              "radial-gradient(circle at 1px 1px, rgba(148,163,184,0.35) 1px, transparent 0)",
            backgroundSize: "10px 10px",
          }}
        />
        <motion.div
          key={playKey}
          initial={initial}
          animate={animate}
          transition={transition}
          className="relative z-10 flex items-center justify-center"
        >
          {isTextMorph ? (
            <span className="text-xs font-bold tracking-wider bg-gradient-to-r from-fuchsia-300 to-sky-300 bg-clip-text text-transparent">
              MOTION
            </span>
          ) : preset.engine_type === "bundle" ? (
            <div className="flex items-center gap-1">
              <div className="h-5 w-5 rounded bg-teal-400/80" />
              <div className="h-5 w-7 rounded bg-sky-400/80" />
              <div className="h-5 w-4 rounded bg-indigo-400/80" />
            </div>
          ) : preset.engine_type === "morph" ? (
            <div className="h-8 w-12 rounded-md bg-gradient-to-br from-violet-500 to-sky-400 shadow-md flex items-center justify-center">
              <Layers className="w-3.5 h-3.5 text-white" />
            </div>
          ) : (
            <div className="h-7 w-11 rounded-md bg-gradient-to-br from-sky-400 to-indigo-500 shadow-md flex items-center justify-center">
              {preset.category === "emphasis" ? (
                <Sparkles className="w-3.5 h-3.5 text-white" />
              ) : (
                <Wand2 className="w-3.5 h-3.5 text-white" />
              )}
            </div>
          )}
        </motion.div>

        <button
          type="button"
          onClick={triggerReplay}
          title="Chạy thử preview"
          className="absolute bottom-1 right-1 p-1 rounded-md bg-slate-900/80 text-slate-400 hover:text-white hover:bg-slate-800 opacity-0 group-hover:opacity-100 transition-opacity"
        >
          <Play className="w-2.5 h-2.5 fill-current" />
        </button>
      </div>

      {/* Info */}
      <div className="flex items-start justify-between gap-1 mb-1">
        <h3 className="text-xs font-semibold text-slate-100 leading-tight line-clamp-1">
          {preset.name}
        </h3>
      </div>

      <div className="flex items-center justify-between gap-1 mt-auto">
        <span
          className={`inline-flex items-center px-1.5 py-0.5 text-[10px] font-medium rounded border ${badge.cls}`}
        >
          {badge.label}
        </span>
        {preset.is_custom && (
          <span className="text-[10px] text-emerald-400/90 font-medium">★</span>
        )}
      </div>
    </div>
  );
}
