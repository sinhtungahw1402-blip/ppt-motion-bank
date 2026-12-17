const API_BASE = "";

async function request(path, options = {}) {
  const res = await fetch(`${API_BASE}${path}`, {
    headers: {
      "Content-Type": "application/json",
      ...(options.headers || {}),
    },
    ...options,
  });

  let data = null;
  try {
    data = await res.json();
  } catch {
    data = null;
  }

  if (!res.ok) {
    const msg =
      (data && (data.detail || data.message || data.error)) ||
      `Lỗi máy chủ (${res.status})`;
    throw new Error(msg);
  }
  return data;
}

export const api = {
  getStatus: () => request("/api/status"),
  getPresets: () => request("/api/presets"),
  createPreset: (payload) =>
    request("/api/presets", { method: "POST", body: JSON.stringify(payload) }),
  updatePreset: (id, payload) =>
    request(`/api/presets/${encodeURIComponent(id)}`, {
      method: "PUT",
      body: JSON.stringify(payload),
    }),
  deletePreset: (id) =>
    request(`/api/presets/${encodeURIComponent(id)}`, { method: "DELETE" }),
  reloadPresets: () => request("/api/presets/reload", { method: "POST" }),
  exportPresets: (includeDefaults = false) =>
    request(`/api/presets/export?include_defaults=${includeDefaults}`),
  importPresets: (payload) =>
    request("/api/presets/import", {
      method: "POST",
      body: JSON.stringify(payload),
    }),
  applyPreset: (id, overrides = {}) =>
    request(`/api/apply/${encodeURIComponent(id)}`, {
      method: "POST",
      body: JSON.stringify({ overrides }),
    }),
  captureFromSlide: (payload) =>
    request("/api/capture", { method: "POST", body: JSON.stringify(payload) }),
  getTemplates: () => request("/api/templates"),
  composeSlide: (payload) =>
    request("/api/templates/compose", {
      method: "POST",
      body: JSON.stringify(payload),
    }),
  getDecks: () => request("/api/decks"),
  composeDeck: (payload) =>
    request("/api/decks/compose", {
      method: "POST",
      body: JSON.stringify(payload),
    }),
  getBackgrounds: () => request("/api/backgrounds"),
  applyBackground: (payload) =>
    request("/api/backgrounds/apply", {
      method: "POST",
      body: JSON.stringify(payload),
    }),
  analyzeVideo: (payload) =>
    request("/api/video/analyze", {
      method: "POST",
      body: JSON.stringify(payload),
    }),
  getSettings: () => request("/api/settings"),
  updateSettings: (payload) =>
    request("/api/settings", { method: "PUT", body: JSON.stringify(payload) }),
  checkUpdate: (manifestUrl) =>
    request(
      manifestUrl
        ? `/api/update/check?manifest_url=${encodeURIComponent(manifestUrl)}`
        : "/api/update/check"
    ),
  installUpdate: (payload) =>
    request("/api/update/install", {
      method: "POST",
      body: JSON.stringify(payload),
    }),
};
