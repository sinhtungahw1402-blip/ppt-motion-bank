import React, { useRef, useState } from "react";
import {
  X,
  Download,
  Upload,
  FolderSync,
  Sparkles,
  Loader2,
  Check,
  CloudDownload,
  RefreshCw,
} from "lucide-react";

export function CaptureModal({ open, onClose, onCapture, capturing }) {
  const [mode, setMode] = useState("animation");
  const [name, setName] = useState("");
  const [description, setDescription] = useState("");

  if (!open) return null;

  const handleSubmit = async (e) => {
    e.preventDefault();
    const ok = await onCapture({
      mode,
      name: name.trim() || null,
      description: description.trim() || null,
      save_to_bank: true,
    });
    if (ok) {
      setName("");
      setDescription("");
      onClose();
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 backdrop-blur-sm p-3">
      <div className="w-full max-w-sm rounded-2xl border border-slate-700 bg-slate-900 p-4 shadow-2xl">
        <div className="flex items-center justify-between mb-3">
          <div className="flex items-center gap-1.5 text-sm font-bold text-white">
            <Sparkles className="w-4 h-4 text-amber-400" />
            <span>Học hiệu ứng từ Slide</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="space-y-3">
          <div className="grid grid-cols-2 gap-2">
            <button
              type="button"
              onClick={() => setMode("animation")}
              className={`rounded-xl border p-2.5 text-left transition-all ${
                mode === "animation"
                  ? "border-sky-400 bg-sky-500/15 text-white"
                  : "border-slate-800 bg-slate-950 text-slate-400"
              }`}
            >
              <div className="text-xs font-semibold">Animation</div>
              <div className="text-[10px] text-slate-400 mt-0.5">
                Đọc hiệu ứng trên Shape đang chọn
              </div>
            </button>
            <button
              type="button"
              onClick={() => setMode("morph")}
              className={`rounded-xl border p-2.5 text-left transition-all ${
                mode === "morph"
                  ? "border-violet-400 bg-violet-500/15 text-white"
                  : "border-slate-800 bg-slate-950 text-slate-400"
              }`}
            >
              <div className="text-xs font-semibold">Morph</div>
              <div className="text-[10px] text-slate-400 mt-0.5">
                So sánh Slide N với Slide N+1
              </div>
            </button>
          </div>

          <div className="space-y-1.5">
            <label className="text-[11px] font-medium text-slate-300">
              Tên Preset (tùy chọn)
            </label>
            <input
              value={name}
              onChange={(e) => setName(e.target.value)}
              placeholder="Để trống để tự đặt tên theo Slide..."
              className="w-full rounded-lg bg-slate-950 border border-slate-700 px-2.5 py-1.5 text-xs text-white focus:border-sky-400 focus:outline-none"
            />
          </div>

          <div className="space-y-1.5">
            <label className="text-[11px] font-medium text-slate-300">
              Mô tả (tùy chọn)
            </label>
            <textarea
              value={description}
              onChange={(e) => setDescription(e.target.value)}
              rows={2}
              placeholder="Ghi chú cách dùng..."
              className="w-full rounded-lg bg-slate-950 border border-slate-700 px-2.5 py-1.5 text-xs text-white focus:border-sky-400 focus:outline-none"
            />
          </div>

          <button
            type="submit"
            disabled={capturing}
            className="w-full inline-flex items-center justify-center gap-1.5 rounded-xl bg-amber-500 hover:bg-amber-400 disabled:opacity-60 px-3 py-2 text-xs font-bold text-slate-950"
          >
            {capturing ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Check className="w-3.5 h-3.5" />
            )}
            Học & Lưu vào Ngân hàng
          </button>
        </form>
      </div>
    </div>
  );
}

export function SettingsModal({
  open,
  settings,
  updateInfo,
  checkingUpdate,
  installingUpdate,
  onCheckUpdate,
  onInstallUpdate,
  onClose,
  onSaveSettings,
  onExportJson,
  onImportJson,
}) {
  const [bankDir, setBankDir] = useState(settings?.user_bank_dir || "");
  const [manifestUrl, setManifestUrl] = useState(
    settings?.update_manifest_url || ""
  );
  const [autoCheck, setAutoCheck] = useState(
    settings?.auto_check_updates ?? true
  );
  const [saving, setSaving] = useState(false);
  const fileRef = useRef(null);

  React.useEffect(() => {
    if (settings?.user_bank_dir) setBankDir(settings.user_bank_dir);
    if (settings?.update_manifest_url !== undefined) {
      setManifestUrl(settings.update_manifest_url);
    }
    if (settings?.auto_check_updates !== undefined) {
      setAutoCheck(Boolean(settings.auto_check_updates));
    }
  }, [settings]);

  if (!open) return null;

  const handleSave = async (e) => {
    e.preventDefault();
    setSaving(true);
    try {
      await onSaveSettings({
        user_bank_dir: bankDir.trim(),
        update_manifest_url: manifestUrl.trim(),
        auto_check_updates: autoCheck,
      });
      onClose();
    } finally {
      setSaving(false);
    }
  };

  const handleImportFile = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const json = JSON.parse(text);
      await onImportJson(json);
      onClose();
    } catch {
      alert("Tệp JSON không hợp lệ.");
    } finally {
      e.target.value = "";
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 backdrop-blur-sm p-3">
      <div className="w-full max-w-sm rounded-2xl border border-slate-700 bg-slate-900 p-4 shadow-2xl space-y-4">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-1.5 text-sm font-bold text-white">
            <FolderSync className="w-4 h-4 text-sky-400" />
            <span>Cài đặt & Đồng bộ Ngân hàng</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSave} className="space-y-2.5">
          <div>
            <label className="text-[11px] font-medium text-slate-300 block mb-1">
              Thư mục User Bank (OneDrive / Google Drive / LAN)
            </label>
            <input
              value={bankDir}
              onChange={(e) => setBankDir(e.target.value)}
              placeholder="C:\Users\...\OneDrive\PPTMotionBank"
              className="w-full rounded-lg bg-slate-950 border border-slate-700 px-2.5 py-1.5 text-xs text-white font-mono focus:border-sky-400 focus:outline-none"
            />
            <p className="text-[10px] text-slate-400 mt-1">
              Trỏ tới thư mục đồng bộ đám mây để dùng chung preset trên nhiều máy Windows.
            </p>
          </div>

          <button
            type="submit"
            disabled={saving}
            className="w-full rounded-xl bg-sky-500 hover:bg-sky-400 disabled:opacity-60 px-3 py-2 text-xs font-bold text-slate-950"
          >
            {saving ? "Đang lưu..." : "Lưu cài đặt & Tải lại"}
          </button>
        </form>

        {/* Cập nhật phiên bản Online */}
        <div className="border-t border-slate-800 pt-3 space-y-2">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-1.5 text-[11px] font-semibold text-sky-300 uppercase tracking-wider">
              <CloudDownload className="w-3.5 h-3.5" />
              Cập nhật Online (v{settings?.app_version || "1.0.0"})
            </div>
            <button
              type="button"
              disabled={checkingUpdate}
              onClick={() => onCheckUpdate(manifestUrl.trim())}
              className="inline-flex items-center gap-1 rounded-md bg-slate-800 hover:bg-slate-700 border border-slate-700 px-2 py-1 text-[10px] font-semibold text-slate-200"
            >
              <RefreshCw
                className={`w-3 h-3 ${checkingUpdate ? "animate-spin text-sky-400" : ""}`}
              />
              {checkingUpdate ? "Đang kiểm tra..." : "Kiểm tra ngay"}
            </button>
          </div>

          <input
            value={manifestUrl}
            onChange={(e) => setManifestUrl(e.target.value)}
            placeholder="URL tệp latest.json hoặc GitHub Releases API..."
            className="w-full rounded-lg bg-slate-950 border border-slate-700 px-2.5 py-1.5 text-[11px] text-slate-200 font-mono focus:border-sky-400 focus:outline-none"
          />

          <label className="flex items-center gap-2 text-[11px] text-slate-300 cursor-pointer">
            <input
              type="checkbox"
              checked={autoCheck}
              onChange={(e) => setAutoCheck(e.target.checked)}
              className="rounded border-slate-700 bg-slate-950 text-sky-500"
            />
            Tự động kiểm tra bản mới khi có mạng
          </label>

          {updateInfo && (
            <div
              className={`rounded-lg border p-2 text-[11px] space-y-1.5 ${
                updateInfo.update_available
                  ? "border-emerald-500/40 bg-emerald-950/40 text-emerald-100"
                  : "border-slate-800 bg-slate-950/70 text-slate-300"
              }`}
            >
              <div className="font-medium">{updateInfo.message}</div>
              {updateInfo.update_available && updateInfo.changelog && (
                <div className="text-[10px] text-slate-300 whitespace-pre-line max-h-20 overflow-y-auto">
                  {updateInfo.changelog}
                </div>
              )}
              {updateInfo.update_available && updateInfo.download_url && (
                <button
                  type="button"
                  disabled={installingUpdate}
                  onClick={() => onInstallUpdate(updateInfo)}
                  className="w-full inline-flex items-center justify-center gap-1.5 rounded-lg bg-emerald-500 hover:bg-emerald-400 disabled:opacity-60 px-2.5 py-1.5 text-xs font-bold text-slate-950"
                >
                  {installingUpdate ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <CloudDownload className="w-3.5 h-3.5" />
                  )}
                  {installingUpdate
                    ? "Đang tải & nâng cấp..."
                    : `Cập nhật ngay lên v${updateInfo.latest_version}`}
                </button>
              )}
            </div>
          )}
        </div>

        <div className="border-t border-slate-800 pt-3 space-y-2">
          <div className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
            Sao lưu & Chia sẻ Preset (.json)
          </div>
          <div className="grid grid-cols-2 gap-2">
            <button
              type="button"
              onClick={onExportJson}
              className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-700 bg-slate-800 hover:bg-slate-700 px-2.5 py-2 text-xs font-medium text-slate-200"
            >
              <Download className="w-3.5 h-3.5 text-sky-400" />
              Xuất JSON
            </button>
            <button
              type="button"
              onClick={() => fileRef.current?.click()}
              className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-700 bg-slate-800 hover:bg-slate-700 px-2.5 py-2 text-xs font-medium text-slate-200"
            >
              <Upload className="w-3.5 h-3.5 text-emerald-400" />
              Nhập JSON
            </button>
            <input
              ref={fileRef}
              type="file"
              accept=".json,application/json"
              onChange={handleImportFile}
              className="hidden"
            />
          </div>
        </div>
      </div>
    </div>
  );
}
