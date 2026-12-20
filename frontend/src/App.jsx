import React, { useCallback, useEffect, useMemo, useState } from "react";
import {
  Search,
  RefreshCw,
  Settings,
  Pin,
  PinOff,
  Sparkles,
  Layers,
  LayoutTemplate,
  Film,
  Image as ImageIcon,
  CheckCircle2,
  AlertCircle,
  CloudDownload,
} from "lucide-react";
import { api } from "./api";
import PresetCard from "./components/PresetCard";
import QuickInspector from "./components/QuickInspector";
import SlideComposerTab from "./components/SlideComposerTab";
import BackgroundBankTab from "./components/BackgroundBankTab";
import VideoRefTab from "./components/VideoRefTab";
import { CaptureModal, SettingsModal } from "./components/Modals";

const FILTER_TABS = [
  { id: "all", label: "Tất cả" },
  { id: "entrance", label: "Xuất hiện" },
  { id: "emphasis", label: "Nhấn mạnh" },
  { id: "exit", label: "Biến mất" },
  { id: "transition", label: "Chuyển cảnh" },
  { id: "morph", label: "Morph" },
  { id: "morph_text", label: "Morph Chữ" },
  { id: "custom", label: "Của tôi" },
];

export default function App() {
  const [status, setStatus] = useState({
    connected: false,
    slide_index: null,
    selected_count: 0,
    presentation_name: null,
    error: "Đang kết nối PowerPoint...",
  });
  const [presets, setPresets] = useState([]);
  const [templates, setTemplates] = useState([]);
  const [decks, setDecks] = useState([]);
  const [motionProfiles, setMotionProfiles] = useState([]);
  const [backgrounds, setBackgrounds] = useState([]);
  const [settings, setSettings] = useState({ always_on_top: true });

  const [mainTab, setMainTab] = useState("bank"); // bank | composer | video
  const [category, setCategory] = useState("all");
  const [query, setQuery] = useState("");
  const [selectedPreset, setSelectedPreset] = useState(null);

  const [applying, setApplying] = useState(false);
  const [composing, setComposing] = useState(false);
  const [capturing, setCapturing] = useState(false);
  const [reloading, setReloading] = useState(false);

  const [captureOpen, setCaptureOpen] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [toast, setToast] = useState(null);
  const [updateInfo, setUpdateInfo] = useState(null);
  const [checkingUpdate, setCheckingUpdate] = useState(false);
  const [installingUpdate, setInstallingUpdate] = useState(false);

  const showToast = useCallback((type, message) => {
    setToast({ type, message, id: Date.now() });
  }, []);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 3500);
    return () => clearTimeout(t);
  }, [toast]);

  const loadInitialData = useCallback(async () => {
    try {
      const [pRes, tRes, dRes, bgRes, sRes] = await Promise.all([
        api.getPresets(),
        api.getTemplates(),
        api.getDecks(),
        api.getBackgrounds(),
        api.getSettings(),
      ]);
      setPresets(pRes.presets || []);
      setTemplates(tRes.templates || []);
      setDecks(dRes.decks || []);
      setMotionProfiles(dRes.motion_profiles || []);
      setBackgrounds(bgRes.backgrounds || []);
      setSettings(sRes || { always_on_top: true });
      if (sRes?.auto_check_updates !== false) {
        api
          .checkUpdate(sRes?.update_manifest_url)
          .then((u) => {
            if (u && u.update_available) setUpdateInfo(u);
          })
          .catch(() => {});
      }
    } catch (err) {
      showToast("error", err.message);
    }
  }, [showToast]);

  useEffect(() => {
    loadInitialData();
  }, [loadInitialData]);

  // Polling trạng thái PowerPoint mỗi 1.5s
  useEffect(() => {
    let active = true;
    const poll = async () => {
      try {
        const res = await api.getStatus();
        if (active) setStatus(res);
      } catch {
        if (active) {
          setStatus((prev) => ({
            ...prev,
            connected: false,
            error: "Không kết nối được máy chủ cục bộ (127.0.0.1:8765).",
          }));
        }
      }
    };
    poll();
    const timer = setInterval(poll, 1500);
    return () => {
      active = false;
      clearInterval(timer);
    };
  }, []);

  const filteredPresets = useMemo(() => {
    const q = query.trim().toLowerCase();
    return presets.filter((p) => {
      if (category === "custom") {
        if (!p.is_custom && p.category !== "custom") return false;
      } else if (category !== "all" && p.category !== category) {
        return false;
      }
      if (!q) return true;
      const haystack = [
        p.name,
        p.description,
        ...(p.tags || []),
      ]
        .join(" ")
        .toLowerCase();
      return haystack.includes(q);
    });
  }, [presets, category, query]);

  const handleReload = async () => {
    setReloading(true);
    try {
      await api.reloadPresets();
      const pRes = await api.getPresets();
      setPresets(pRes.presets || []);
      showToast("success", `Đã tải lại ${pRes.count} hiệu ứng từ Ngân hàng.`);
    } catch (err) {
      showToast("error", err.message);
    } finally {
      setReloading(false);
    }
  };

  const handleToggleTopmost = async () => {
    const next = !settings.always_on_top;
    try {
      const res = await api.updateSettings({ always_on_top: next });
      setSettings(res.settings);
      showToast(
        "success",
        next ? "Đã ghim cửa sổ luôn nổi trên PowerPoint." : "Đã tắt chế độ luôn nổi."
      );
    } catch (err) {
      showToast("error", err.message);
    }
  };

  const handleApplyPreset = async (preset, overrides) => {
    setApplying(true);
    try {
      const res = await api.applyPreset(preset.id, overrides);
      if (preset.engine_type === "morph") {
        showToast(
          "success",
          `Đã tạo Slide #${res.new_slide_index} Morph (${res.mode}) cho ${res.morphed_shapes_count} đối tượng!`
        );
      } else if (preset.engine_type === "transition") {
        showToast("success", res.message || `Đã áp dụng chuyển cảnh "${preset.name}"!`);
      } else if (preset.engine_type === "bundle") {
        showToast("success", res.message || "Đã tạo Slide từ chùm hiệu ứng!");
      } else {
        showToast(
          "success",
          `Đã áp dụng "${preset.name}" (${res.effects_added} hiệu ứng) lên ${res.affected_shapes_count} đối tượng!`
        );
      }
    } catch (err) {
      showToast("error", err.message);
    } finally {
      setApplying(false);
    }
  };

  const handleSaveAsNew = async (preset, overrides) => {
    try {
      const clone = JSON.parse(JSON.stringify(preset));
      delete clone.id;
      delete clone.is_custom;
      clone.name = `${preset.name} (Bản sao)`;
      clone.category = "custom";
      // Cập nhật default cho editable_params theo giá trị vừa kéo
      if (Array.isArray(clone.editable_params)) {
        clone.editable_params = clone.editable_params.map((p) =>
          overrides[p.key] !== undefined ? { ...p, default: overrides[p.key] } : p
        );
      }
      const res = await api.createPreset(clone);
      setPresets((prev) => [...prev, res.preset]);
      setSelectedPreset(res.preset);
      showToast("success", `Đã lưu "${res.preset.name}" vào mục Của tôi!`);
    } catch (err) {
      showToast("error", err.message);
    }
  };

  const handleUpdateCustom = async (id, updates) => {
    try {
      const res = await api.updatePreset(id, updates);
      setPresets((prev) => prev.map((p) => (p.id === id ? res.preset : p)));
      setSelectedPreset(res.preset);
      showToast("success", "Đã cập nhật Preset tùy chỉnh.");
    } catch (err) {
      showToast("error", err.message);
    }
  };

  const handleDeleteCustom = async (id) => {
    try {
      await api.deletePreset(id);
      setPresets((prev) => prev.filter((p) => p.id !== id));
      setSelectedPreset(null);
      showToast("success", "Đã xóa Preset tùy chỉnh.");
    } catch (err) {
      showToast("error", err.message);
    }
  };

  const handleCapture = async (payload) => {
    setCapturing(true);
    try {
      const res = await api.captureFromSlide(payload);
      if (res.preset) {
        setPresets((prev) => [...prev, res.preset]);
        setSelectedPreset(res.preset);
        setMainTab("bank");
        setCategory("custom");
        showToast("success", `Đã học và lưu "${res.preset.name}" vào Ngân hàng!`);
      }
      return true;
    } catch (err) {
      showToast("error", err.message);
      return false;
    } finally {
      setCapturing(false);
    }
  };

  const handleComposeSlide = async (payload) => {
    setComposing(true);
    try {
      const res = await api.composeSlide(payload);
      showToast("success", res.message || "Đã tạo Slide mẫu trong PowerPoint!");
    } catch (err) {
      showToast("error", err.message);
    } finally {
      setComposing(false);
    }
  };

  const handleComposeDeck = async (payload) => {
    setComposing(true);
    try {
      const res = await api.composeDeck(payload);
      showToast("success", res.message || "Đã chèn trọn bộ bài thuyết trình!");
    } catch (err) {
      showToast("error", err.message);
    } finally {
      setComposing(false);
    }
  };

  const handleApplyBackground = async (payload) => {
    setApplying(true);
    try {
      const res = await api.applyBackground(payload);
      showToast("success", res.message || "Đã áp dụng nền Slide thành công!");
    } catch (err) {
      showToast("error", err.message);
    } finally {
      setApplying(false);
    }
  };

  const handleAnalyzeVideo = async (payload) => {
    try {
      const res = await api.analyzeVideo(payload);
      showToast(
        "success",
        `Đã tổng hợp ${res.beats_detected} tầng hiệu ứng theo phong cách ${res.style}!`
      );
      return res;
    } catch (err) {
      showToast("error", err.message);
      return null;
    }
  };

  const handleSaveBundle = async (bundlePreset) => {
    try {
      const res = await api.createPreset(bundlePreset);
      setPresets((prev) => [...prev, res.preset]);
      showToast("success", `Đã lưu chùm hiệu ứng "${res.preset.name}" vào mục Của tôi!`);
    } catch (err) {
      showToast("error", err.message);
    }
  };

  const handleComposeFromBundle = async (analysisResult) => {
    const plan = analysisResult.morph_plan;
    if (plan && plan.suggested_deck_id) {
      const rawTitle = (analysisResult.video_name || "")
        .replace(/\.[^.]+$/, "")
        .replace(/^(Mẫu Slide|Mau Slide)\s*/i, "")
        .trim();
      await handleComposeDeck({
        deck_id: plan.suggested_deck_id,
        enable_morph_transitions: true,
        meta: rawTitle ? { deck_title: rawTitle.toUpperCase() } : undefined,
      });
      return;
    }
    await handleComposeSlide({
      template_id: analysisResult.recommended_template || "tpl_editorial_kpi",
      theme: "clean_light",
      bundle_steps: analysisResult.steps || [],
    });
  };

  const handleSaveSettings = async (updates) => {
    try {
      const res = await api.updateSettings(updates);
      setSettings(res.settings);
      const pRes = await api.getPresets();
      setPresets(pRes.presets || []);
      showToast("success", "Đã cập nhật thư mục đồng bộ & tải lại Ngân hàng.");
    } catch (err) {
      showToast("error", err.message);
    }
  };

  const handleExportJson = async () => {
    try {
      const data = await api.exportPresets(false);
      const blob = new Blob([JSON.stringify(data, null, 2)], {
        type: "application/json",
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "ppt_motion_bank_custom.json";
      a.click();
      URL.revokeObjectURL(url);
      showToast("success", "Đã xuất tệp JSON thành công.");
    } catch (err) {
      showToast("error", err.message);
    }
  };

  const handleCheckUpdate = async (manifestUrl) => {
    setCheckingUpdate(true);
    try {
      const res = await api.checkUpdate(manifestUrl);
      setUpdateInfo(res);
      if (res.update_available) {
        showToast("success", res.message);
      } else if (res.status === "ok") {
        showToast("success", res.message);
      } else {
        showToast("error", res.message);
      }
    } catch (err) {
      showToast("error", err.message);
    } finally {
      setCheckingUpdate(false);
    }
  };

  const handleInstallUpdate = async (info) => {
    if (!info?.download_url) return;
    setInstallingUpdate(true);
    try {
      const res = await api.installUpdate({
        download_url: info.download_url,
        sha256: info.sha256 || null,
        silent: true,
      });
      showToast("success", res.message);
    } catch (err) {
      showToast("error", err.message);
    } finally {
      setInstallingUpdate(false);
    }
  };

  const handleImportJson = async (json) => {
    try {
      const res = await api.importPresets(json);
      const pRes = await api.getPresets();
      setPresets(pRes.presets || []);
      showToast("success", `Đã nhập ${res.imported_count} preset tùy chỉnh!`);
    } catch (err) {
      showToast("error", err.message);
    }
  };

  return (
    <div className="flex flex-col h-screen w-full max-w-[460px] mx-auto bg-slate-950 text-slate-100 select-none">
      {/* Header trạng thái kết nối PowerPoint */}
      <header className="shrink-0 border-b border-slate-800/90 bg-slate-900/90 px-3 py-2.5">
        <div className="flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <div className="relative flex h-2.5 w-2.5 shrink-0">
              {status.connected && (
                <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-emerald-400 opacity-75" />
              )}
              <span
                className={`relative inline-flex rounded-full h-2.5 w-2.5 ${
                  status.connected ? "bg-emerald-400" : "bg-rose-500"
                }`}
              />
            </div>
            <div className="min-w-0">
              <div className="text-xs font-bold tracking-tight text-white truncate">
                PPT Motion Bank
              </div>
              <div
                className="text-[10px] text-slate-400 truncate"
                title={status.error || status.presentation_name || ""}
              >
                {status.connected
                  ? `Slide #${status.slide_index} — Đang chọn ${status.selected_count} đối tượng`
                  : "Chưa kết nối PowerPoint"}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={() => setCaptureOpen(true)}
              title="Học hiệu ứng từ Slide đang mở"
              className="inline-flex items-center gap-1 rounded-lg bg-amber-500/15 hover:bg-amber-500/25 border border-amber-500/30 px-2 py-1 text-[11px] font-semibold text-amber-300 transition-colors"
            >
              <Sparkles className="w-3 h-3" />
              Học Slide
            </button>
            <button
              type="button"
              onClick={handleToggleTopmost}
              title={
                settings.always_on_top
                  ? "Đang ghim luôn nổi (Always on Top)"
                  : "Bật ghim luôn nổi"
              }
              className={`p-1.5 rounded-lg border transition-colors ${
                settings.always_on_top
                  ? "bg-sky-500/15 border-sky-500/30 text-sky-300"
                  : "border-transparent text-slate-400 hover:bg-slate-800 hover:text-white"
              }`}
            >
              {settings.always_on_top ? (
                <Pin className="w-3.5 h-3.5" />
              ) : (
                <PinOff className="w-3.5 h-3.5" />
              )}
            </button>
            <button
              type="button"
              onClick={handleReload}
              title="Tải lại Ngân hàng hiệu ứng"
              className="p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 ${reloading ? "animate-spin text-sky-400" : ""}`}
              />
            </button>
            <button
              type="button"
              onClick={() => setSettingsOpen(true)}
              title="Cài đặt đồng bộ & Xuất/Nhập JSON"
              className="p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
            >
              <Settings className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        {/* 4 Chế độ làm việc chính */}
        <div className="grid grid-cols-4 gap-1 mt-2.5 p-1 rounded-xl bg-slate-950 border border-slate-800/80">
          <button
            type="button"
            onClick={() => setMainTab("bank")}
            className={`inline-flex items-center justify-center gap-1 rounded-lg py-1.5 text-[10.5px] font-semibold transition-all ${
              mainTab === "bank"
                ? "bg-slate-800 text-white shadow"
                : "text-slate-400 hover:text-slate-200"
            }`}
          >
            <Layers className="w-3 h-3 text-sky-400" />
            Hiệu ứng
          </button>
          <button
            type="button"
            onClick={() => setMainTab("composer")}
            className={`inline-flex items-center justify-center gap-1 rounded-lg py-1.5 text-[10.5px] font-semibold transition-all ${
              mainTab === "composer"
                ? "bg-slate-800 text-white shadow"
                : "text-slate-400 hover:text-slate-200"
            }`}
          >
            <LayoutTemplate className="w-3 h-3 text-amber-400" />
            Slide Mẫu
          </button>
          <button
            type="button"
            onClick={() => setMainTab("backgrounds")}
            className={`inline-flex items-center justify-center gap-1 rounded-lg py-1.5 text-[10.5px] font-semibold transition-all ${
              mainTab === "backgrounds"
                ? "bg-slate-800 text-white shadow"
                : "text-slate-400 hover:text-slate-200"
            }`}
          >
            <ImageIcon className="w-3 h-3 text-emerald-400" />
            Nền Slide
          </button>
          <button
            type="button"
            onClick={() => setMainTab("video")}
            className={`inline-flex items-center justify-center gap-1 rounded-lg py-1.5 text-[10.5px] font-semibold transition-all ${
              mainTab === "video"
                ? "bg-slate-800 text-white shadow"
                : "text-slate-400 hover:text-slate-200"
            }`}
          >
            <Film className="w-3 h-3 text-teal-400" />
            Học Video
          </button>
        </div>
      </header>

      {/* Banner thông báo có bản cập nhật mới Online */}
      {updateInfo?.update_available && (
        <div className="shrink-0 bg-emerald-950/90 border-b border-emerald-500/30 px-3 py-1.5 flex items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 text-[11px] text-emerald-200 min-w-0">
            <CloudDownload className="w-3.5 h-3.5 text-emerald-400 shrink-0" />
            <span className="truncate">
              Có bản mới <strong>v{updateInfo.latest_version}</strong>!
            </span>
          </div>
          <button
            type="button"
            onClick={() => setSettingsOpen(true)}
            className="shrink-0 rounded-md bg-emerald-500 hover:bg-emerald-400 px-2 py-0.5 text-[10px] font-bold text-slate-950"
          >
            Cập nhật
          </button>
        </div>
      )}

      {/* Nội dung chính */}
      <main className="flex-1 overflow-y-auto">
        {mainTab === "bank" && (
          <div className="p-3 space-y-2.5">
            {/* Tìm kiếm */}
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="Tìm hiệu ứng, morph, KPI, stagger..."
                className="w-full rounded-xl bg-slate-900 border border-slate-800 pl-8 pr-3 py-1.5 text-xs text-white placeholder:text-slate-500 focus:border-sky-400 focus:outline-none"
              />
            </div>

            {/* Tab lọc danh mục */}
            <div className="flex items-center gap-1 overflow-x-auto pb-1">
              {FILTER_TABS.map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setCategory(tab.id)}
                  className={`shrink-0 px-2.5 py-1 rounded-full text-[11px] font-medium transition-colors ${
                    category === tab.id
                      ? "bg-sky-500 text-slate-950 font-semibold"
                      : "bg-slate-900 text-slate-400 border border-slate-800 hover:text-slate-200"
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>

            {/* Lưới 2 cột thẻ Preset */}
            {filteredPresets.length === 0 ? (
              <div className="rounded-xl border border-dashed border-slate-800 p-6 text-center text-xs text-slate-500">
                Không tìm thấy hiệu ứng nào phù hợp.
              </div>
            ) : (
              <div className="grid grid-cols-2 gap-2 pb-4">
                {filteredPresets.map((preset) => (
                  <PresetCard
                    key={preset.id}
                    preset={preset}
                    isSelected={selectedPreset?.id === preset.id}
                    onSelect={setSelectedPreset}
                  />
                ))}
              </div>
            )}
          </div>
        )}

        {mainTab === "composer" && (
          <SlideComposerTab
            templates={templates}
            decks={decks}
            motionProfiles={motionProfiles}
            presets={presets}
            composing={composing}
            onCompose={handleComposeSlide}
            onComposeDeck={handleComposeDeck}
          />
        )}

        {mainTab === "backgrounds" && (
          <BackgroundBankTab
            backgrounds={backgrounds}
            applying={applying}
            onApplyBackground={handleApplyBackground}
          />
        )}

        {mainTab === "video" && (
          <VideoRefTab
            onAnalyzeVideo={handleAnalyzeVideo}
            onSaveBundle={handleSaveBundle}
            onComposeFromBundle={handleComposeFromBundle}
            composing={composing}
          />
        )}
      </main>

      {/* Quick Inspector khi đang ở tab Ngân hàng và có chọn Preset */}
      {mainTab === "bank" && selectedPreset && (
        <QuickInspector
          preset={selectedPreset}
          applying={applying}
          onApply={handleApplyPreset}
          onSaveAsNew={handleSaveAsNew}
          onUpdateCustom={handleUpdateCustom}
          onDeleteCustom={handleDeleteCustom}
          onClose={() => setSelectedPreset(null)}
        />
      )}

      {/* Toast thông báo */}
      {toast && (
        <div className="fixed bottom-3 left-1/2 -translate-x-1/2 z-50 w-[calc(100%-24px)] max-w-[360px]">
          <div
            className={`flex items-start gap-2 rounded-xl border px-3 py-2 text-xs shadow-xl backdrop-blur ${
              toast.type === "error"
                ? "bg-rose-950/95 border-rose-500/40 text-rose-100"
                : "bg-emerald-950/95 border-emerald-500/40 text-emerald-100"
            }`}
          >
            {toast.type === "error" ? (
              <AlertCircle className="w-4 h-4 text-rose-400 shrink-0 mt-0.5" />
            ) : (
              <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0 mt-0.5" />
            )}
            <span className="leading-snug">{toast.message}</span>
          </div>
        </div>
      )}

      {/* Modals */}
      <CaptureModal
        open={captureOpen}
        onClose={() => setCaptureOpen(false)}
        onCapture={handleCapture}
        capturing={capturing}
      />
      <SettingsModal
        open={settingsOpen}
        settings={settings}
        updateInfo={updateInfo}
        checkingUpdate={checkingUpdate}
        installingUpdate={installingUpdate}
        onCheckUpdate={handleCheckUpdate}
        onInstallUpdate={handleInstallUpdate}
        onClose={() => setSettingsOpen(false)}
        onSaveSettings={handleSaveSettings}
        onExportJson={handleExportJson}
        onImportJson={handleImportJson}
      />
    </div>
  );
}
