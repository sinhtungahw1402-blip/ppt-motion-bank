import React, { useEffect, useState } from "react";
import {
  Play,
  CopyPlus,
  Trash2,
  Pencil,
  Check,
  X,
  SlidersHorizontal,
  Loader2,
} from "lucide-react";

const SELECT_LABELS = {
  from_left: "Từ trái sang phải",
  from_right: "Từ phải sang trái",
  from_bottom: "Từ dưới lên trên",
  from_top: "Từ trên xuống dưới",
  push_off_canvas_radial: "Đẩy nền tỏa ra ngoài",
  push_left: "Đẩy nền sang trái",
  shrink_to_bottom: "Thu nhỏ xuống đáy",
  keep_still: "Giữ nguyên nền",
};

export default function QuickInspector({
  preset,
  applying,
  onApply,
  onSaveAsNew,
  onUpdateCustom,
  onDeleteCustom,
  onClose,
}) {
  const [values, setValues] = useState({});
  const [editingMeta, setEditingMeta] = useState(false);
  const [editName, setEditName] = useState("");
  const [editDesc, setEditDesc] = useState("");

  useEffect(() => {
    if (!preset) return;
    const defaults = {};
    (preset.editable_params || []).forEach((p) => {
      defaults[p.key] = p.default;
    });
    setValues(defaults);
    setEditingMeta(false);
    setEditName(preset.name || "");
    setEditDesc(preset.description || "");
  }, [preset]);

  if (!preset) return null;

  const params = preset.editable_params || [];

  const handleParamChange = (key, val) => {
    setValues((prev) => ({ ...prev, [key]: val }));
  };

  const handleSaveMeta = async () => {
    if (!editName.trim()) return;
    await onUpdateCustom(preset.id, {
      name: editName.trim(),
      description: editDesc.trim(),
    });
    setEditingMeta(false);
  };

  return (
    <div className="border-t border-slate-800 bg-slate-900/95 backdrop-blur px-3 py-3 shadow-2xl">
      {/* Header */}
      <div className="flex items-start justify-between gap-2 mb-2">
        <div className="min-w-0 flex-1">
          {editingMeta ? (
            <div className="space-y-1.5">
              <input
                value={editName}
                onChange={(e) => setEditName(e.target.value)}
                className="w-full rounded-md bg-slate-950 border border-slate-700 px-2 py-1 text-xs text-white focus:border-sky-400 focus:outline-none"
                placeholder="Tên preset..."
              />
              <textarea
                value={editDesc}
                onChange={(e) => setEditDesc(e.target.value)}
                rows={2}
                className="w-full rounded-md bg-slate-950 border border-slate-700 px-2 py-1 text-[11px] text-slate-200 focus:border-sky-400 focus:outline-none"
                placeholder="Mô tả..."
              />
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={handleSaveMeta}
                  className="inline-flex items-center gap-1 px-2 py-1 rounded bg-emerald-600 hover:bg-emerald-500 text-[11px] font-medium text-white"
                >
                  <Check className="w-3 h-3" /> Lưu
                </button>
                <button
                  type="button"
                  onClick={() => setEditingMeta(false)}
                  className="inline-flex items-center gap-1 px-2 py-1 rounded bg-slate-800 hover:bg-slate-700 text-[11px] text-slate-300"
                >
                  <X className="w-3 h-3" /> Hủy
                </button>
              </div>
            </div>
          ) : (
            <>
              <div className="flex items-center gap-1.5">
                <SlidersHorizontal className="w-3.5 h-3.5 text-sky-400 shrink-0" />
                <h3 className="text-xs font-bold text-white truncate">
                  {preset.name}
                </h3>
              </div>
              <p className="text-[11px] text-slate-400 mt-0.5 leading-snug line-clamp-2">
                {preset.description}
              </p>
            </>
          )}
        </div>

        <div className="flex items-center gap-1 shrink-0">
          {preset.is_custom && !editingMeta && (
            <>
              <button
                type="button"
                onClick={() => setEditingMeta(true)}
                title="Sửa tên/mô tả"
                className="p-1.5 rounded-lg text-slate-400 hover:text-sky-300 hover:bg-slate-800"
              >
                <Pencil className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={() => onDeleteCustom(preset.id)}
                title="Xóa preset tùy chỉnh"
                className="p-1.5 rounded-lg text-slate-400 hover:text-rose-400 hover:bg-slate-800"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            </>
          )}
          <button
            type="button"
            onClick={onClose}
            title="Đóng bảng tùy chỉnh"
            className="p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {/* Dynamic Controls from editable_params */}
      {params.length > 0 && (
        <div className="space-y-2.5 my-2.5 max-h-40 overflow-y-auto pr-1">
          {params.map((param) => {
            const val = values[param.key] ?? param.default;
            if (param.type === "slider") {
              return (
                <div key={param.key} className="space-y-1">
                  <div className="flex items-center justify-between text-[11px]">
                    <span className="text-slate-300">{param.label}</span>
                    <span className="font-mono text-sky-300 font-medium">
                      {typeof val === "number" ? Number(val.toFixed(2)) : val}
                    </span>
                  </div>
                  <input
                    type="range"
                    min={param.min}
                    max={param.max}
                    step={param.step}
                    value={val}
                    onChange={(e) =>
                      handleParamChange(param.key, parseFloat(e.target.value))
                    }
                    className="w-full h-1.5 bg-slate-800 rounded-lg appearance-none cursor-pointer accent-sky-400"
                  />
                </div>
              );
            }
            if (param.type === "select") {
              return (
                <div key={param.key} className="flex items-center justify-between gap-2 text-[11px]">
                  <span className="text-slate-300 shrink-0">{param.label}</span>
                  <select
                    value={val}
                    onChange={(e) => handleParamChange(param.key, e.target.value)}
                    className="rounded-md bg-slate-950 border border-slate-700 px-2 py-1 text-[11px] text-slate-100 focus:border-sky-400 focus:outline-none max-w-[180px]"
                  >
                    {(param.options || []).map((opt) => (
                      <option key={opt} value={opt}>
                        {SELECT_LABELS[opt] || opt}
                      </option>
                    ))}
                  </select>
                </div>
              );
            }
            if (param.type === "toggle") {
              return (
                <label
                  key={param.key}
                  className="flex items-center justify-between text-[11px] cursor-pointer"
                >
                  <span className="text-slate-300">{param.label}</span>
                  <input
                    type="checkbox"
                    checked={Boolean(val)}
                    onChange={(e) => handleParamChange(param.key, e.target.checked)}
                    className="h-4 w-4 rounded border-slate-700 bg-slate-950 text-sky-500 focus:ring-sky-500"
                  />
                </label>
              );
            }
            return null;
          })}
        </div>
      )}

      {/* Actions */}
      <div className="flex items-center gap-2 pt-1">
        <button
          type="button"
          disabled={applying}
          onClick={() => onApply(preset, values)}
          className="flex-1 inline-flex items-center justify-center gap-1.5 rounded-lg bg-gradient-to-r from-sky-500 to-indigo-500 hover:from-sky-400 hover:to-indigo-400 disabled:opacity-60 px-3 py-2 text-xs font-semibold text-white shadow-md shadow-sky-500/20 transition-all"
        >
          {applying ? (
            <Loader2 className="w-3.5 h-3.5 animate-spin" />
          ) : (
            <Play className="w-3.5 h-3.5 fill-current" />
          )}
          {preset.engine_type === "bundle"
            ? "Tạo Slide từ Chùm mẫu"
            : "Áp dụng vào PowerPoint"}
        </button>

        <button
          type="button"
          onClick={() => onSaveAsNew(preset, values)}
          title="Lưu thành Preset mới với thông số vừa chỉnh"
          className="inline-flex items-center justify-center gap-1 rounded-lg border border-slate-700 bg-slate-800 hover:bg-slate-700 px-2.5 py-2 text-xs font-medium text-slate-200 transition-colors"
        >
          <CopyPlus className="w-3.5 h-3.5" />
          Lưu mới
        </button>
      </div>
    </div>
  );
}
