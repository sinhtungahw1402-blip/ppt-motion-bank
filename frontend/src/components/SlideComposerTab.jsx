import React, { useEffect, useState } from "react";
import {
  LayoutTemplate,
  Sparkles,
  Shuffle,
  Loader2,
  Wand2,
  CheckCircle2,
  Palette,
} from "lucide-react";

const THEME_OPTIONS = [
  { id: "modern_dark", label: "Tối Hiện đại", swatch: "from-slate-900 to-sky-500" },
  { id: "clean_light", label: "Sáng Tối giản", swatch: "from-slate-100 to-blue-500" },
  { id: "editorial_warm", label: "Ấm Editorial", swatch: "from-amber-100 to-orange-500" },
];

export default function SlideComposerTab({
  templates,
  presets,
  composing,
  onCompose,
}) {
  const [selectedTplId, setSelectedTplId] = useState(
    templates[0]?.id || "tpl_editorial_kpi"
  );
  const [theme, setTheme] = useState("modern_dark");
  const [customMode, setCustomMode] = useState(false);
  const [pickedPresets, setPickedPresets] = useState([
    "ent_editorial_slide_fade",
    "ent_clean_wipe_reveal",
    "ent_stagger_cascade",
    "emp_kpi_pulse",
  ]);
  const [badge, setBadge] = useState("");
  const [title, setTitle] = useState("");
  const [subtitle, setSubtitle] = useState("");

  useEffect(() => {
    if (templates.length > 0 && !templates.find((t) => t.id === selectedTplId)) {
      setSelectedTplId(templates[0].id);
    }
  }, [templates, selectedTplId]);

  const currentTpl =
    templates.find((t) => t.id === selectedTplId) || templates[0];

  const animPresets = presets.filter((p) => p.engine_type === "animation");

  const togglePresetPick = (id) => {
    setPickedPresets((prev) => {
      if (prev.includes(id)) return prev.filter((x) => x !== id);
      if (prev.length >= 5) return prev;
      return [...prev, id];
    });
  };

  const handleRandomCombo = () => {
    if (animPresets.length < 2) return;
    const shuffled = [...animPresets].sort(() => Math.random() - 0.5);
    setPickedPresets(shuffled.slice(0, 4).map((p) => p.id));
    setCustomMode(true);
  };

  const handleCreate = () => {
    const contentPayload = {};
    if (badge.trim()) contentPayload.badge = badge.trim();
    if (title.trim()) contentPayload.title = title.trim();
    if (subtitle.trim()) contentPayload.subtitle = subtitle.trim();

    onCompose({
      template_id: selectedTplId,
      theme,
      custom_preset_ids: customMode && pickedPresets.length > 0 ? pickedPresets : null,
      content: Object.keys(contentPayload).length > 0 ? contentPayload : null,
    });
  };

  return (
    <div className="p-3 space-y-3 pb-6">
      <div className="rounded-xl border border-sky-500/25 bg-gradient-to-br from-sky-500/10 to-indigo-500/10 p-2.5">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-sky-300">
          <LayoutTemplate className="w-4 h-4" />
          <span>Tự động phối hợp tạo Slide mẫu</span>
        </div>
        <p className="text-[11px] text-slate-300 mt-1 leading-relaxed">
          Tự động dựng bố cục đẹp mắt kèm nhiều hiệu ứng phối hợp nhịp nhàng, sẵn các khung chữ để bạn nhập nội dung trực tiếp.
        </p>
      </div>

      {/* Chọn mẫu Slide */}
      <div className="space-y-1.5">
        <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
          1. Chọn bố cục Slide mẫu
        </label>
        <div className="space-y-1.5">
          {templates.map((tpl) => {
            const active = tpl.id === selectedTplId;
            return (
              <button
                key={tpl.id}
                type="button"
                onClick={() => setSelectedTplId(tpl.id)}
                className={`w-full text-left rounded-xl border p-2.5 transition-all ${
                  active
                    ? "border-sky-400 bg-slate-800/90 ring-1 ring-sky-400/30"
                    : "border-slate-800 bg-slate-900/70 hover:border-slate-700"
                }`}
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-white">
                    {tpl.name}
                  </span>
                  <span className="text-[10px] px-1.5 py-0.5 rounded bg-slate-800 text-sky-300 border border-slate-700">
                    {tpl.slide_count} Slide · {tpl.effects_plan?.length || 0} hiệu ứng
                  </span>
                </div>
                <p className="text-[11px] text-slate-400 mt-1 leading-snug">
                  {tpl.description}
                </p>
              </button>
            );
          })}
        </div>
      </div>

      {/* Bảng màu */}
      <div className="space-y-1.5">
        <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 flex items-center gap-1">
          <Palette className="w-3.5 h-3.5" /> 2. Bảng màu thiết kế
        </label>
        <div className="grid grid-cols-3 gap-1.5">
          {THEME_OPTIONS.map((t) => (
            <button
              key={t.id}
              type="button"
              onClick={() => setTheme(t.id)}
              className={`rounded-lg border p-1.5 text-center transition-all ${
                theme === t.id
                  ? "border-sky-400 bg-slate-800 text-white"
                  : "border-slate-800 bg-slate-900/70 text-slate-400 hover:border-slate-700"
              }`}
            >
              <div
                className={`h-3 w-full rounded bg-gradient-to-r ${t.swatch} mb-1`}
              />
              <span className="text-[10px] font-medium block truncate">
                {t.label}
              </span>
            </button>
          ))}
        </div>
      </div>

      {/* Tùy chọn Tự phối hiệu ứng */}
      <div className="rounded-xl border border-slate-800 bg-slate-900/70 p-2.5 space-y-2">
        <div className="flex items-center justify-between">
          <label className="flex items-center gap-1.5 text-xs font-medium text-slate-200 cursor-pointer">
            <input
              type="checkbox"
              checked={customMode}
              onChange={(e) => setCustomMode(e.target.checked)}
              className="rounded border-slate-700 bg-slate-950 text-sky-500"
            />
            Tự chọn chùm hiệu ứng phối hợp
          </label>
          <button
            type="button"
            onClick={handleRandomCombo}
            className="inline-flex items-center gap-1 text-[11px] text-sky-400 hover:text-sky-300 font-medium"
          >
            <Shuffle className="w-3 h-3" /> Phối ngẫu nhiên
          </button>
        </div>

        {customMode && (
          <div className="flex flex-wrap gap-1 pt-1">
            {animPresets.map((p) => {
              const selected = pickedPresets.includes(p.id);
              return (
                <button
                  key={p.id}
                  type="button"
                  onClick={() => togglePresetPick(p.id)}
                  className={`inline-flex items-center gap-1 px-2 py-1 rounded-md text-[10px] border transition-colors ${
                    selected
                      ? "bg-sky-500/20 border-sky-400 text-sky-200"
                      : "bg-slate-950 border-slate-800 text-slate-400 hover:text-slate-200"
                  }`}
                >
                  {selected && <CheckCircle2 className="w-2.5 h-2.5" />}
                  {p.name}
                </button>
              );
            })}
          </div>
        )}
      </div>

      {/* Nội dung nhanh (tùy chọn) */}
      <div className="space-y-1.5">
        <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
          3. Nội dung khởi tạo (để trống để dùng mẫu)
        </label>
        <input
          value={badge}
          onChange={(e) => setBadge(e.target.value)}
          placeholder={currentTpl?.default_content?.badge || "Nhãn đầu mục..."}
          className="w-full rounded-lg bg-slate-900 border border-slate-800 px-2.5 py-1.5 text-xs text-white placeholder:text-slate-500 focus:border-sky-400 focus:outline-none"
        />
        <input
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          placeholder={currentTpl?.default_content?.title || "Tiêu đề chính..."}
          className="w-full rounded-lg bg-slate-900 border border-slate-800 px-2.5 py-1.5 text-xs text-white placeholder:text-slate-500 focus:border-sky-400 focus:outline-none"
        />
        <input
          value={subtitle}
          onChange={(e) => setSubtitle(e.target.value)}
          placeholder={currentTpl?.default_content?.subtitle || "Mô tả phụ..."}
          className="w-full rounded-lg bg-slate-900 border border-slate-800 px-2.5 py-1.5 text-xs text-white placeholder:text-slate-500 focus:border-sky-400 focus:outline-none"
        />
      </div>

      <button
        type="button"
        disabled={composing}
        onClick={handleCreate}
        className="w-full inline-flex items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-sky-500 via-indigo-500 to-violet-500 hover:from-sky-400 hover:to-violet-400 disabled:opacity-60 px-4 py-2.5 text-xs font-bold text-white shadow-lg shadow-indigo-500/25 transition-all"
      >
        {composing ? (
          <Loader2 className="w-4 h-4 animate-spin" />
        ) : (
          <Wand2 className="w-4 h-4" />
        )}
        Tạo Slide Mẫu trong PowerPoint
      </button>
    </div>
  );
}
