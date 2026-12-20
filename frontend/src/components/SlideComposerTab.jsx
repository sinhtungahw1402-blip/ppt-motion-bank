import React, { useEffect, useMemo, useState } from "react";
import {
  LayoutTemplate,
  Shuffle,
  Loader2,
  Wand2,
  CheckCircle2,
  Palette,
  FilePlus2,
  Layers,
  BookOpen,
  Sparkles,
} from "lucide-react";

const THEME_OPTIONS = [
  { id: "modern_dark", label: "Tối Neon", swatch: "from-slate-900 via-sky-500 to-indigo-400" },
  { id: "clean_light", label: "Sáng Pro", swatch: "from-slate-100 via-blue-500 to-sky-400" },
  { id: "editorial_warm", label: "Ấm Cam", swatch: "from-amber-100 via-orange-500 to-amber-500" },
  { id: "purple_mbti", label: "Tím MBTI", swatch: "from-purple-950 via-purple-600 to-yellow-400" },
  { id: "eco_green", label: "Xanh Eco", swatch: "from-emerald-50 via-emerald-500 to-teal-600" },
  { id: "crimson_drama", label: "Đỏ Đô", swatch: "from-rose-950 via-rose-600 to-amber-400" },
  { id: "ceremonial_red", label: "Đỏ Đại Hội", swatch: "from-red-900 via-red-700 to-yellow-400" },
];

const TEMPLATE_CATEGORIES = [
  { id: "all", label: "Tất cả (10)" },
  { id: "cards", label: "Thẻ & KPI" },
  { id: "diagram", label: "Sơ đồ" },
  { id: "kinetic", label: "Kinetic & CV" },
  { id: "morph", label: "Morph" },
];

const DECK_CATEGORIES = [
  { id: "all", label: "Tất cả (20)" },
  { id: "business", label: "Doanh nghiệp" },
  { id: "education", label: "Giáo dục" },
  { id: "report", label: "Hội nghị" },
  { id: "culture", label: "Văn hóa" },
  { id: "academic", label: "Học thuật" },
  { id: "creative", label: "Sáng tạo" },
];

export default function SlideComposerTab({
  templates,
  decks = [],
  motionProfiles = [],
  presets,
  composing,
  onCompose,
  onComposeDeck,
}) {
  const [composerMode, setComposerMode] = useState("deck"); // deck | single
  const [deckCategory, setDeckCategory] = useState("all");
  const [selectedDeckId, setSelectedDeckId] = useState(
    decks[0]?.id || "deck_ceremonial_report"
  );
  const [selectedMotionProfile, setSelectedMotionProfile] = useState("");
  const [enableMorph, setEnableMorph] = useState(true);
  const [deckTitle, setDeckTitle] = useState("");
  const [deckSubtitle, setDeckSubtitle] = useState("");
  const [deckAuthor, setDeckAuthor] = useState("");

  const [tplCategory, setTplCategory] = useState("all");
  const [selectedTplId, setSelectedTplId] = useState(
    templates[0]?.id || "tpl_editorial_kpi"
  );
  const [theme, setTheme] = useState("modern_dark");
  const [targetMode, setTargetMode] = useState("insert_current"); // insert_current | new_slide
  const [applyBg, setApplyBg] = useState(true);
  const [clickMode, setClickMode] = useState("by_item"); // by_item | custom_group | by_section | auto_all
  const [itemsPerClick, setItemsPerClick] = useState(2);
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

  const filteredTemplates = useMemo(() => {
    if (tplCategory === "all") return templates;
    return templates.filter((t) => t.category === tplCategory);
  }, [templates, tplCategory]);

  useEffect(() => {
    if (templates.length > 0 && !templates.find((t) => t.id === selectedTplId)) {
      setSelectedTplId(templates[0].id);
    }
  }, [templates, selectedTplId]);

  const filteredDecks = useMemo(() => {
    if (deckCategory === "all") return decks;
    return decks.filter((d) => d.category === deckCategory);
  }, [decks, deckCategory]);

  const currentTpl =
    templates.find((t) => t.id === selectedTplId) || templates[0];
  const currentDeck =
    decks.find((d) => d.id === selectedDeckId) || decks[0];

  const handleSelectDeck = (d) => {
    setSelectedDeckId(d.id);
    if (d.theme) setTheme(d.theme);
    setSelectedMotionProfile(d.motion_profile || "");
  };

  const handleCreateDeck = () => {
    if (!onComposeDeck || !currentDeck) return;
    const metaPayload = {};
    if (deckTitle.trim()) metaPayload.deck_title = deckTitle.trim();
    if (deckSubtitle.trim()) metaPayload.subtitle = deckSubtitle.trim();
    if (deckAuthor.trim()) metaPayload.author = deckAuthor.trim();

    onComposeDeck({
      deck_id: currentDeck.id,
      theme,
      meta: Object.keys(metaPayload).length > 0 ? metaPayload : null,
      click_mode: clickMode,
      items_per_click: clickMode === "custom_group" ? itemsPerClick : 1,
      enable_morph_transitions: enableMorph,
      motion_profile: selectedMotionProfile || currentDeck.motion_profile || null,
    });
  };

  const animPresets = presets.filter((p) => p.engine_type === "animation");

  const handleSelectTemplate = (tpl) => {
    setSelectedTplId(tpl.id);
    if (tpl.theme) setTheme(tpl.theme);
  };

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
      target_mode: targetMode,
      apply_background: applyBg,
      click_mode: clickMode,
      items_per_click: clickMode === "custom_group" ? itemsPerClick : 1,
      custom_preset_ids:
        customMode && pickedPresets.length > 0 ? pickedPresets : null,
      content: Object.keys(contentPayload).length > 0 ? contentPayload : null,
    });
  };

  return (
    <div className="p-3 space-y-3 pb-6">
      {/* Chuyển đổi giữa Bộ Bài nhiều Slide vs Slide Đơn */}
      <div className="grid grid-cols-2 gap-1 p-1 rounded-xl bg-slate-900 border border-slate-800">
        <button
          type="button"
          onClick={() => setComposerMode("deck")}
          className={`inline-flex items-center justify-center gap-1.5 rounded-lg py-1.5 text-[11px] font-bold transition-all ${
            composerMode === "deck"
              ? "bg-gradient-to-r from-amber-500 to-orange-500 text-slate-950 shadow"
              : "text-slate-400 hover:text-slate-200"
          }`}
        >
          <BookOpen className="w-3.5 h-3.5" />
          Bộ Bài ({decks.length || 6} hệ thống)
        </button>
        <button
          type="button"
          onClick={() => setComposerMode("single")}
          className={`inline-flex items-center justify-center gap-1.5 rounded-lg py-1.5 text-[11px] font-bold transition-all ${
            composerMode === "single"
              ? "bg-sky-500 text-slate-950 shadow"
              : "text-slate-400 hover:text-slate-200"
          }`}
        >
          <LayoutTemplate className="w-3.5 h-3.5" />
          Slide Đơn ({templates.length})
        </button>
      </div>

      {composerMode === "deck" ? (
        <>
          <div className="rounded-xl border border-amber-500/30 bg-gradient-to-br from-amber-500/10 to-rose-500/10 p-2.5">
            <div className="flex items-center gap-1.5 text-xs font-semibold text-amber-300">
              <Sparkles className="w-4 h-4" />
              <span>Chèn Trọn Bộ Bài Nhiều Slide Hoàn Chỉnh</span>
            </div>
            <p className="text-[11px] text-slate-300 mt-1 leading-relaxed">
              Học theo phong cách <strong>Bí Kíp Slide</strong> & <strong>9Slide</strong>: 1 cú bấm chèn ngay 5–7 slide đồng bộ từ Trang bìa → Mục lục → Nội dung → Kết bài, sẵn chuyển cảnh Morph!
            </p>
          </div>

          {/* Danh sách 20 Bộ Bài hoàn chỉnh */}
          <div className="space-y-1.5">
            <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
              1. Chọn Hệ thống Bài mẫu ({filteredDecks.length}/{decks.length} bộ)
            </label>
            <div className="flex items-center gap-1 overflow-x-auto pb-1">
              {DECK_CATEGORIES.map((cat) => (
                <button
                  key={cat.id}
                  type="button"
                  onClick={() => setDeckCategory(cat.id)}
                  className={`shrink-0 px-2 py-1 rounded-full text-[10px] font-medium transition-colors ${
                    deckCategory === cat.id
                      ? "bg-amber-500 text-slate-950 font-semibold"
                      : "bg-slate-900 text-slate-400 border border-slate-800 hover:text-slate-200"
                  }`}
                >
                  {cat.label}
                </button>
              ))}
            </div>
            <div className="space-y-1.5 max-h-60 overflow-y-auto pr-1">
              {filteredDecks.map((d) => {
                const active = d.id === selectedDeckId;
                return (
                  <button
                    key={d.id}
                    type="button"
                    onClick={() => handleSelectDeck(d)}
                    className={`w-full text-left rounded-xl border p-2.5 transition-all ${
                      active
                        ? "border-amber-400 bg-slate-800/95 ring-1 ring-amber-400/35"
                        : "border-slate-800 bg-slate-900/70 hover:border-slate-700"
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <span className="text-xs font-bold text-white leading-snug">
                        {d.name}
                      </span>
                      <span className="shrink-0 text-[10px] px-1.5 py-0.5 rounded bg-amber-500/20 text-amber-300 border border-amber-500/30 font-semibold">
                        {d.slide_count} Slide
                      </span>
                    </div>
                    {d.hero_image && (
                      <img
                        src={`/api/assets/images/${d.hero_image}`}
                        alt=""
                        className="mt-1.5 h-20 w-full rounded-lg object-cover border border-slate-700/70"
                        loading="lazy"
                      />
                    )}
                    {d.layout_label && (
                      <div className="text-[10px] text-amber-300 mt-1 font-semibold">
                        🎨 Bố cục riêng: {d.layout_label}
                      </div>
                    )}
                    {d.motion_label && (
                      <div className="text-[10px] text-emerald-300 mt-0.5 font-medium">
                        ⚡ Hiệu ứng riêng: {d.motion_label}
                      </div>
                    )}
                    <div className="text-[10px] text-sky-300/90 mt-0.5 font-medium">
                      ★ {d.inspiration}
                    </div>
                    <p className="text-[11px] text-slate-400 mt-0.5 leading-snug">
                      {d.description}
                    </p>
                    {active && Array.isArray(d.slides_outline) && (
                      <div className="mt-2 pt-2 border-t border-slate-700/70 space-y-0.5">
                        {d.slides_outline.map((line) => (
                          <div key={line} className="text-[10px] text-slate-300">
                            {line}
                          </div>
                        ))}
                      </div>
                    )}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Tùy chọn Phong cách hiệu ứng động & chuyển cảnh */}
          {motionProfiles.length > 0 && (
            <div className="space-y-1">
              <label className="text-[11px] font-semibold uppercase tracking-wider text-emerald-300 block">
                ⚡ Phong cách hiệu ứng bộ bài (có thể đổi tùy ý)
              </label>
              <select
                value={selectedMotionProfile || currentDeck?.motion_profile || ""}
                onChange={(e) => setSelectedMotionProfile(e.target.value)}
                className="w-full rounded-lg bg-slate-900 border border-slate-700 px-2.5 py-1.5 text-[11px] text-slate-100 focus:border-emerald-400 focus:outline-none"
              >
                {motionProfiles.map((mp) => (
                  <option key={mp.id} value={mp.id}>
                    {mp.label}
                  </option>
                ))}
              </select>
            </div>
          )}

          {/* Bảng màu đồng bộ toàn bài */}
          <div className="space-y-1.5">
            <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 flex items-center gap-1">
              <Palette className="w-3.5 h-3.5" /> 2. Bảng màu đồng bộ toàn bài
            </label>
            <div className="grid grid-cols-4 gap-1.5">
              {THEME_OPTIONS.map((t) => (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => setTheme(t.id)}
                  className={`rounded-lg border p-1 text-center transition-all ${
                    theme === t.id
                      ? "border-amber-400 bg-slate-800 text-white"
                      : "border-slate-800 bg-slate-900/70 text-slate-400 hover:border-slate-700"
                  }`}
                >
                  <div className={`h-2.5 w-full rounded bg-gradient-to-r ${t.swatch} mb-1`} />
                  <span className="text-[9.5px] font-medium block truncate">{t.label}</span>
                </button>
              ))}
            </div>
          </div>

          {/* Nhịp bấm chuột + Morph giữa các slide */}
          <div className="rounded-xl border border-slate-800 bg-slate-900/80 p-2.5 space-y-2">
            <label className="text-[11px] font-semibold uppercase tracking-wider text-sky-300 block">
              3. Nhịp bấm chuột & Chuyển cảnh Morph
            </label>
            <div className="grid grid-cols-2 gap-1.5">
              {[
                { id: "by_item", label: "Bấm hiện từng ô (1-1)", desc: "Click từng thẻ/khung" },
                { id: "custom_group", label: "Gộp nhiều ô / lần bấm", desc: "Chạy cùng lúc 2, 3, 4 ô" },
                { id: "by_section", label: "Theo từng khu vực", desc: "Mở đầu → Thẻ → Nhấn" },
                { id: "auto_all", label: "1 lần bấm chạy hết", desc: "Chạy tự động từng slide" },
              ].map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => setClickMode(m.id)}
                  className={`rounded-lg border p-1.5 text-left transition-all ${
                    clickMode === m.id
                      ? "border-sky-400 bg-sky-500/15 text-white"
                      : "border-slate-800 bg-slate-950 text-slate-400 hover:text-slate-200"
                  }`}
                >
                  <div className="text-[11px] font-semibold leading-tight">{m.label}</div>
                  <div className="text-[9.5px] text-slate-400 mt-0.5">{m.desc}</div>
                </button>
              ))}
            </div>

            {clickMode === "custom_group" && (
              <div className="flex items-center justify-between gap-2 pt-1 border-t border-slate-800/80">
                <span className="text-[11px] text-slate-300">Số ô chạy cùng lúc:</span>
                <div className="flex items-center gap-1">
                  {[1, 2, 3, 4].map((num) => (
                    <button
                      key={num}
                      type="button"
                      onClick={() => setItemsPerClick(num)}
                      className={`w-7 h-7 rounded-lg text-xs font-bold border ${
                        itemsPerClick === num
                          ? "border-sky-400 bg-sky-500 text-slate-950"
                          : "border-slate-700 bg-slate-950 text-slate-300"
                      }`}
                    >
                      {num}
                    </button>
                  ))}
                </div>
              </div>
            )}

            <label className="flex items-center gap-2 text-[11px] text-slate-300 cursor-pointer pt-1">
              <input
                type="checkbox"
                checked={enableMorph}
                onChange={(e) => setEnableMorph(e.target.checked)}
                className="rounded border-slate-700 bg-slate-950 text-amber-500"
              />
              Tự động bật chuyển cảnh Morph mượt giữa các Slide
            </label>
          </div>

          {/* Thông tin trang bìa tùy chọn */}
          <div className="space-y-1.5">
            <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
              4. Tiêu đề bài thuyết trình (để trống dùng mẫu sẵn)
            </label>
            <input
              value={deckTitle}
              onChange={(e) => setDeckTitle(e.target.value)}
              placeholder={currentDeck?.default_meta?.deck_title || "Tên bài thuyết trình..."}
              className="w-full rounded-lg bg-slate-900 border border-slate-800 px-2.5 py-1.5 text-xs text-white placeholder:text-slate-500 focus:border-amber-400 focus:outline-none"
            />
            <input
              value={deckSubtitle}
              onChange={(e) => setDeckSubtitle(e.target.value)}
              placeholder={currentDeck?.default_meta?.subtitle || "Phụ đề..."}
              className="w-full rounded-lg bg-slate-900 border border-slate-800 px-2.5 py-1.5 text-xs text-white placeholder:text-slate-500 focus:border-amber-400 focus:outline-none"
            />
            <input
              value={deckAuthor}
              onChange={(e) => setDeckAuthor(e.target.value)}
              placeholder={currentDeck?.default_meta?.author || "Đơn vị / Người trình bày..."}
              className="w-full rounded-lg bg-slate-900 border border-slate-800 px-2.5 py-1.5 text-xs text-white placeholder:text-slate-500 focus:border-amber-400 focus:outline-none"
            />
          </div>

          <button
            type="button"
            disabled={composing}
            onClick={handleCreateDeck}
            className="w-full inline-flex items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-amber-500 via-orange-500 to-rose-500 hover:from-amber-400 hover:to-rose-400 disabled:opacity-60 px-4 py-2.5 text-xs font-bold text-slate-950 shadow-lg shadow-orange-500/25 transition-all"
          >
            {composing ? (
              <Loader2 className="w-4 h-4 animate-spin" />
            ) : (
              <Wand2 className="w-4 h-4" />
            )}
            Chèn Trọn Bộ {currentDeck?.slide_count || 6} Slide vào PowerPoint
          </button>
        </>
      ) : (
        <>
      {/* Banner hướng dẫn */}
      <div className="rounded-xl border border-sky-500/25 bg-gradient-to-br from-sky-500/10 to-indigo-500/10 p-2.5">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-sky-300">
          <LayoutTemplate className="w-4 h-4" />
          <span>Kho 10 Mẫu Slide chuẩn 9Slide (Sẵn hiệu ứng)</span>
        </div>
        <p className="text-[11px] text-slate-300 mt-1 leading-relaxed">
          Chèn thẳng khung chữ, màu sắc, biểu tượng và hiệu ứng vào trang slide trắng. Sau khi chèn chỉ cần sửa chữ & kéo đổi kích thước!
        </p>
      </div>

      {/* Chế độ chèn đích */}
      <div className="space-y-1.5">
        <div className="grid grid-cols-2 gap-1.5">
          <button
            type="button"
            onClick={() => setTargetMode("insert_current")}
            className={`inline-flex items-center justify-center gap-1.5 rounded-lg border px-2 py-1.5 text-[11px] font-semibold transition-all ${
              targetMode === "insert_current"
                ? "border-sky-400 bg-sky-500/20 text-sky-200"
                : "border-slate-800 bg-slate-900 text-slate-400 hover:text-slate-200"
            }`}
          >
            <Layers className="w-3.5 h-3.5" />
            Chèn vào Slide hiện tại
          </button>
          <button
            type="button"
            onClick={() => setTargetMode("new_slide")}
            className={`inline-flex items-center justify-center gap-1.5 rounded-lg border px-2 py-1.5 text-[11px] font-semibold transition-all ${
              targetMode === "new_slide"
                ? "border-indigo-400 bg-indigo-500/20 text-indigo-200"
                : "border-slate-800 bg-slate-900 text-slate-400 hover:text-slate-200"
            }`}
          >
            <FilePlus2 className="w-3.5 h-3.5" />
            Tạo Slide mới
          </button>
        </div>

        <label className="flex items-center gap-2 text-[11px] text-slate-300 cursor-pointer px-0.5">
          <input
            type="checkbox"
            checked={applyBg}
            onChange={(e) => setApplyBg(e.target.checked)}
            className="rounded border-slate-700 bg-slate-950 text-sky-500"
          />
          Tự động tô màu nền Slide theo bảng màu đã chọn
        </label>
      </div>

      {/* Lọc danh mục mẫu Slide */}
      <div className="space-y-1.5">
        <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
          1. Chọn Mẫu Slide ({filteredTemplates.length} mẫu)
        </label>
        <div className="flex items-center gap-1 overflow-x-auto pb-1">
          {TEMPLATE_CATEGORIES.map((cat) => (
            <button
              key={cat.id}
              type="button"
              onClick={() => setTplCategory(cat.id)}
              className={`shrink-0 px-2 py-1 rounded-full text-[10px] font-medium transition-colors ${
                tplCategory === cat.id
                  ? "bg-sky-500 text-slate-950 font-semibold"
                  : "bg-slate-900 text-slate-400 border border-slate-800 hover:text-slate-200"
              }`}
            >
              {cat.label}
            </button>
          ))}
        </div>

        <div className="space-y-1.5 max-h-56 overflow-y-auto pr-1">
          {filteredTemplates.map((tpl) => {
            const active = tpl.id === selectedTplId;
            return (
              <button
                key={tpl.id}
                type="button"
                onClick={() => handleSelectTemplate(tpl)}
                className={`w-full text-left rounded-xl border p-2.5 transition-all ${
                  active
                    ? "border-sky-400 bg-slate-800/95 ring-1 ring-sky-400/35"
                    : "border-slate-800 bg-slate-900/70 hover:border-slate-700"
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <span className="text-xs font-semibold text-white leading-snug">
                    {tpl.name}
                  </span>
                  <span className="shrink-0 text-[10px] px-1.5 py-0.5 rounded bg-slate-800 text-sky-300 border border-slate-700">
                    {tpl.effects_plan?.length || 0} hiệu ứng
                  </span>
                </div>
                {tpl.inspiration && (
                  <div className="text-[10px] text-amber-300/90 mt-0.5 font-medium">
                    ★ Phong cách: {tpl.inspiration}
                  </div>
                )}
                <p className="text-[11px] text-slate-400 mt-0.5 leading-snug line-clamp-2">
                  {tpl.description}
                </p>
              </button>
            );
          })}
        </div>
      </div>

      {/* 6 Bảng màu thiết kế */}
      <div className="space-y-1.5">
        <label className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 flex items-center gap-1">
          <Palette className="w-3.5 h-3.5" /> 2. Bảng màu & Khung văn bản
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

      {/* Nhịp bấm chuột linh hoạt */}
      <div className="rounded-xl border border-slate-800 bg-slate-900/80 p-2.5 space-y-2">
        <label className="text-[11px] font-semibold uppercase tracking-wider text-sky-300 block">
          3. Nhịp bấm chuột trình chiếu
        </label>
        <div className="grid grid-cols-2 gap-1.5">
          {[
            { id: "by_item", label: "Bấm hiện từng ô (1-1)", desc: "Click từng thẻ/khung" },
            { id: "custom_group", label: "Gộp nhiều ô / lần bấm", desc: "Chạy cùng lúc 2, 3, 4 ô" },
            { id: "by_section", label: "Theo từng khu vực", desc: "Mở đầu → Thẻ → Nhấn" },
            { id: "auto_all", label: "1 lần bấm chạy hết", desc: "Chạy tự động cả slide" },
          ].map((m) => (
            <button
              key={m.id}
              type="button"
              onClick={() => setClickMode(m.id)}
              className={`rounded-lg border p-1.5 text-left transition-all ${
                clickMode === m.id
                  ? "border-sky-400 bg-sky-500/15 text-white"
                  : "border-slate-800 bg-slate-950 text-slate-400 hover:text-slate-200"
              }`}
            >
              <div className="text-[11px] font-semibold leading-tight">{m.label}</div>
              <div className="text-[9.5px] text-slate-400 mt-0.5">{m.desc}</div>
            </button>
          ))}
        </div>

        {clickMode === "custom_group" && (
          <div className="flex items-center justify-between gap-2 pt-1 border-t border-slate-800/80">
            <span className="text-[11px] text-slate-300">
              Số phần / ô chạy cùng lúc mỗi lần bấm:
            </span>
            <div className="flex items-center gap-1">
              {[1, 2, 3, 4].map((num) => (
                <button
                  key={num}
                  type="button"
                  onClick={() => setItemsPerClick(num)}
                  className={`w-7 h-7 rounded-lg text-xs font-bold border transition-all ${
                    itemsPerClick === num
                      ? "border-sky-400 bg-sky-500 text-slate-950"
                      : "border-slate-700 bg-slate-950 text-slate-300 hover:border-slate-500"
                  }`}
                >
                  {num}
                </button>
              ))}
            </div>
          </div>
        )}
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
          <div className="flex flex-wrap gap-1 pt-1 max-h-28 overflow-y-auto">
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
          3. Thay nhanh tiêu đề (hoặc để trống sửa trên Slide)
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
        {targetMode === "insert_current"
          ? "Chèn Mẫu vào Slide đang mở"
          : "Tạo Slide Mẫu mới trong PowerPoint"}
      </button>
        </>
      )}
    </div>
  );
}
