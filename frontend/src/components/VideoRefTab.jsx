import React, { useRef, useState } from "react";
import {
  Film,
  Upload,
  Sparkles,
  Loader2,
  BookmarkPlus,
  Wand2,
  Clock,
  Activity,
} from "lucide-react";

/**
 * Quét khung hình video trực tiếp bằng HTML5 <video> + <canvas> hoàn toàn offline,
 * tính toán năng lượng chuyển động, dịch chuyển trọng tâm (dx, dy), độ thay đổi vùng sáng & quét cạnh.
 */
async function extractVideoTelemetry(videoEl, onProgress) {
  const duration = Math.min(300, Math.max(1, videoEl.duration || 4));
  // Quét toàn bộ video: khoảng 2 khung/giây, tối đa 180 khung
  const sampleCount = Math.min(180, Math.max(12, Math.ceil(duration * 2)));

  const w = 96;
  const h = 54;
  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext("2d", { willReadFrequently: true });

  const frames = [];
  let prevGray = null;
  let prevCentroid = null;
  let prevSpread = null;
  let prevLuma = null;

  for (let i = 0; i < sampleCount; i++) {
    const t = (i / Math.max(1, sampleCount - 1)) * Math.max(0.2, duration - 0.1);
    await new Promise((resolve) => {
      const timer = setTimeout(resolve, 2000);
      const handler = () => {
        clearTimeout(timer);
        videoEl.removeEventListener("seeked", handler);
        resolve();
      };
      videoEl.addEventListener("seeked", handler);
      videoEl.currentTime = t;
    });

    ctx.drawImage(videoEl, 0, 0, w, h);
    const img = ctx.getImageData(0, 0, w, h).data;
    const gray = new Float32Array(w * h);

    let lumaSum = 0;
    let rSum = 0, gSum = 0, bSum = 0;
    for (let p = 0; p < w * h; p++) {
      const r = img[p * 4];
      const g = img[p * 4 + 1];
      const b = img[p * 4 + 2];
      const l = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
      gray[p] = l;
      lumaSum += l;
      rSum += r; gSum += g; bSum += b;
    }
    const avgLuma = lumaSum / (w * h);

    if (prevGray) {
      let diffSum = 0;
      let weightedX = 0;
      let weightedY = 0;
      let weightTotal = 0;
      let leftEnergy = 0;
      let rightEnergy = 0;

      for (let y = 0; y < h; y++) {
        for (let x = 0; x < w; x++) {
          const idx = y * w + x;
          const d = Math.abs(gray[idx] - prevGray[idx]);
          diffSum += d;
          if (d > 0.08) {
            weightedX += (x / w) * d;
            weightedY += (y / h) * d;
            weightTotal += d;
            if (x < w / 2) leftEnergy += d;
            else rightEnergy += d;
          }
        }
      }

      const energy = Math.min(1, (diffSum / (w * h)) * 3.5);
      const cx = weightTotal > 0 ? weightedX / weightTotal : 0.5;
      const cy = weightTotal > 0 ? weightedY / weightTotal : 0.5;

      // Ước lượng độ lan rộng của vùng chuyển động (để nhận diện Zoom / Pop)
      let spreadSum = 0;
      if (weightTotal > 0) {
        for (let y = 0; y < h; y++) {
          for (let x = 0; x < w; x++) {
            const d = Math.abs(gray[y * w + x] - prevGray[y * w + x]);
            if (d > 0.08) {
              spreadSum += Math.hypot(x / w - cx, y / h - cy) * d;
            }
          }
        }
      }
      const spread = weightTotal > 0 ? spreadSum / weightTotal : 0.25;

      const dx = prevCentroid ? cx - prevCentroid.x : 0;
      const dy = prevCentroid ? cy - prevCentroid.y : 0;
      const scaleDelta = prevSpread !== null ? spread - prevSpread : 0;
      const lumaDelta = prevLuma !== null ? avgLuma - prevLuma : 0;

      let edgeSweep = null;
      if (energy > 0.12 && Math.abs(leftEnergy - rightEnergy) > (leftEnergy + rightEnergy) * 0.35) {
        edgeSweep = leftEnergy > rightEnergy ? "from_left" : "from_right";
      }

      frames.push({
        t: Number(t.toFixed(2)),
        energy: Number(energy.toFixed(3)),
        dx: Number(dx.toFixed(3)),
        dy: Number(dy.toFixed(3)),
        scale_delta: Number(scaleDelta.toFixed(3)),
        luma_delta: Number(lumaDelta.toFixed(3)),
        edge_sweep: edgeSweep,
        avg_color: [Math.round(rSum / (w * h)), Math.round(gSum / (w * h)), Math.round(bSum / (w * h))],
      });

      prevCentroid = { x: cx, y: cy };
      prevSpread = spread;
    }

    prevGray = gray;
    prevLuma = avgLuma;
    onProgress(Math.round(((i + 1) / sampleCount) * 100));
  }

  return { duration, frames };
}

export default function VideoRefTab({
  onAnalyzeVideo,
  onSaveBundle,
  onComposeFromBundle,
  composing,
}) {
  const videoRef = useRef(null);
  const fileInputRef = useRef(null);

  const [videoUrl, setVideoUrl] = useState(null);
  const [videoName, setVideoName] = useState("");
  const [analyzing, setAnalyzing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [result, setResult] = useState(null);

  const handleFilePick = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (videoUrl) URL.revokeObjectURL(videoUrl);
    const url = URL.createObjectURL(file);
    setVideoUrl(url);
    setVideoName(file.name);
    setResult(null);
    setProgress(0);
  };

  const handleRunAnalysis = async () => {
    if (!videoRef.current || !videoUrl) return;
    setAnalyzing(true);
    setProgress(5);
    try {
      const videoEl = videoRef.current;
      if (videoEl.readyState < 2) {
        await new Promise((resolve) => {
          videoEl.onloadeddata = resolve;
        });
      }
      const { duration, frames } = await extractVideoTelemetry(
        videoEl,
        setProgress
      );
      const res = await onAnalyzeVideo({
        video_name: videoName || "reference_video.mp4",
        duration_sec: duration,
        frames,
        auto_save: false,
      });
      setResult(res);
    } finally {
      setAnalyzing(false);
    }
  };

  const handleDemoAnalysis = async () => {
    setAnalyzing(true);
    setProgress(50);
    try {
      const res = await onAnalyzeVideo({
        video_name: "Demo_Motion_Keynote_2026.mp4",
        duration_sec: 5.2,
        frames: [
          { t: 0.2, energy: 0.34, dx: 0.0, dy: -0.14, scale_delta: 0.02, luma_delta: 0.12 },
          { t: 0.7, energy: 0.03, dx: 0.0, dy: 0.0, scale_delta: 0.0, luma_delta: 0.0 },
          { t: 1.4, energy: 0.29, dx: 0.18, dy: 0.0, scale_delta: 0.0, luma_delta: 0.02, edge_sweep: "from_left" },
          { t: 2.6, energy: 0.41, dx: 0.0, dy: -0.06, scale_delta: 0.07, luma_delta: 0.03 },
          { t: 4.1, energy: 0.39, dx: 0.0, dy: 0.0, scale_delta: 0.11, luma_delta: 0.0 },
        ],
        auto_save: false,
      });
      setProgress(100);
      setResult(res);
    } finally {
      setAnalyzing(false);
    }
  };

  return (
    <div className="p-3 space-y-3 pb-6">
      <div className="rounded-xl border border-teal-500/25 bg-gradient-to-br from-teal-500/10 to-sky-500/10 p-2.5">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-teal-300">
          <Film className="w-4 h-4" />
          <span>Tham khảo Video → Tổng hợp Chùm hiệu ứng</span>
        </div>
        <p className="text-[11px] text-slate-300 mt-1 leading-relaxed">
          Tải lên video motion mẫu (.mp4, .webm, .mov). Công cụ sẽ quét nhịp chuyển động từng khung hình và tổng hợp thành chùm hiệu ứng PowerPoint tương ứng.
        </p>
      </div>

      {/* Khu vực tải video */}
      <input
        ref={fileInputRef}
        type="file"
        accept="video/*"
        onChange={handleFilePick}
        className="hidden"
      />

      <div className="flex gap-2">
        <button
          type="button"
          onClick={() => fileInputRef.current?.click()}
          className="flex-1 inline-flex items-center justify-center gap-1.5 rounded-xl border border-dashed border-slate-700 bg-slate-900/80 hover:border-teal-400 hover:bg-slate-800/80 px-3 py-2.5 text-xs font-medium text-slate-200 transition-colors"
        >
          <Upload className="w-4 h-4 text-teal-400" />
          {videoName ? "Đổi video mẫu" : "Chọn tệp Video mẫu"}
        </button>

        <button
          type="button"
          disabled={analyzing}
          onClick={handleDemoAnalysis}
          title="Chạy thử phân tích với hồ sơ video mẫu có sẵn"
          className="inline-flex items-center justify-center gap-1 rounded-xl border border-slate-700 bg-slate-800 hover:bg-slate-700 px-2.5 py-2 text-[11px] font-medium text-sky-300"
        >
          <Sparkles className="w-3.5 h-3.5" />
          Thử Demo
        </button>
      </div>

      {/* Khung xem trước Video */}
      {videoUrl && (
        <div className="rounded-xl overflow-hidden border border-slate-800 bg-black space-y-2 p-2">
          <video
            ref={videoRef}
            src={videoUrl}
            controls
            muted
            playsInline
            className="w-full max-h-40 rounded-lg object-contain bg-black"
          />
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] text-slate-400 truncate">
              {videoName}
            </span>
            <button
              type="button"
              disabled={analyzing}
              onClick={handleRunAnalysis}
              className="inline-flex items-center gap-1.5 rounded-lg bg-teal-500 hover:bg-teal-400 disabled:opacity-60 px-3 py-1.5 text-xs font-semibold text-slate-950"
            >
              {analyzing ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Activity className="w-3.5 h-3.5" />
              )}
              Phân tích Video
            </button>
          </div>
        </div>
      )}

      {/* Thanh tiến trình quét khung hình */}
      {analyzing && (
        <div className="space-y-1">
          <div className="flex justify-between text-[11px] text-teal-300">
            <span>Đang quét chuyển động khung hình...</span>
            <span>{progress}%</span>
          </div>
          <div className="h-1.5 w-full rounded-full bg-slate-800 overflow-hidden">
            <div
              className="h-full bg-gradient-to-r from-teal-400 to-sky-400 transition-all duration-150"
              style={{ width: `${progress}%` }}
            />
          </div>
        </div>
      )}

      {/* Kết quả Chùm hiệu ứng tổng hợp */}
      {result && (
        <div className="rounded-xl border border-slate-800 bg-slate-900/90 p-3 space-y-2.5">
          <div className="flex items-start justify-between gap-2">
            <div>
              <h4 className="text-xs font-bold text-white">
                {result.bundle_preset?.name}
              </h4>
              <p className="text-[11px] text-teal-300 font-medium mt-0.5">
                {result.style} · {result.beats_detected} tầng hiệu ứng
              </p>
              {result.morph_plan && (
                <p className="text-[11px] text-slate-300 mt-1">
                  Đã quét {result.morph_plan.frames_analyzed} khung hình trong{" "}
                  {result.morph_plan.duration_analyzed_sec}s · ước lượng{" "}
                  {result.morph_plan.estimated_slides} cảnh · điểm Morph{" "}
                  {result.morph_plan.morph_score} · bộ mẫu gợi ý:{" "}
                  {result.morph_plan.suggested_deck_id}
                  {result.morph_plan.effect_signature && (
                    <> · hiệu ứng chủ đạo: {result.morph_plan.effect_signature.dominant_label}</>
                  )}
                </p>
              )}
            </div>
          </div>

          {/* Danh sách từng nhịp hiệu ứng phát hiện được */}
          <div className="space-y-1.5 max-h-52 overflow-y-auto pr-1">
            {(result.steps || []).map((step) => (
              <div
                key={step.step_index}
                className="rounded-lg border border-slate-800 bg-slate-950/80 p-2 space-y-0.5"
              >
                <div className="flex items-center justify-between gap-1">
                  <span className="text-[11px] font-semibold text-sky-300">
                    #{step.step_index} {step.preset_name}
                  </span>
                  <span className="inline-flex items-center gap-0.5 text-[10px] font-mono text-slate-400">
                    <Clock className="w-2.5 h-2.5" />
                    {step.timestamp}s
                  </span>
                </div>
                <div className="text-[10px] text-emerald-300/90">
                  Vai trò: {step.role_label}
                </div>
                <p className="text-[10px] text-slate-400 leading-snug">
                  {step.reason}
                </p>
              </div>
            ))}
          </div>

          <div className="flex flex-col gap-1.5 pt-1">
            <button
              type="button"
              disabled={composing}
              onClick={() => onComposeFromBundle(result)}
              className="w-full inline-flex items-center justify-center gap-1.5 rounded-lg bg-gradient-to-r from-teal-500 to-sky-500 hover:from-teal-400 hover:to-sky-400 disabled:opacity-60 px-3 py-2 text-xs font-bold text-slate-950"
            >
              {composing ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Wand2 className="w-3.5 h-3.5" />
              )}
              Tạo trọn bộ slide Morph từ video này
            </button>

            <button
              type="button"
              onClick={() => onSaveBundle(result.bundle_preset)}
              className="w-full inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-700 bg-slate-800 hover:bg-slate-700 px-3 py-1.5 text-xs font-medium text-slate-200"
            >
              <BookmarkPlus className="w-3.5 h-3.5 text-teal-400" />
              Lưu Chùm hiệu ứng vào Ngân hàng
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
