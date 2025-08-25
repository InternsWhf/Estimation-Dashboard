// frontend/src/api.js

// Use Vite env var if set, otherwise fall back to same-origin.
// In dev, set: VITE_API_BASE=http://localhost:5001
const BASE = (import.meta?.env?.VITE_API_BASE || "").replace(/\/+$/, "");

async function parseJsonSafe(res) {
  const text = await res.text();
  try {
    return JSON.parse(text);
  } catch {
    return { ok: false, error: `Bad JSON (${res.status}): ${text.slice(0, 300)}` };
  }
}

async function apiFetch(path, init) {
  const url = `${BASE}${path.startsWith("/") ? path : `/${path}`}`;
  const res = await fetch(url, init);
  return parseJsonSafe(res);
}

// -------- New: load dropdown options --------
export async function getOptions() {
  return apiFetch("/api/options", { method: "GET" });
}

// -------- Manual calculation (no manual rate fields; backend auto-picks) --------
export async function calcManual(payload) {
  return apiFetch("/api/calc", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
}

// -------- Optional legacy endpoints (kept for compatibility) --------
export async function runEstimator({ file, rm_grade, ht_process, rm_type, material_type }) {
  const fd = new FormData();
  if (file) fd.append("file", file);
  fd.append("rm_grade", rm_grade || "4130");
  fd.append("ht_process", ht_process || "NQT");
  fd.append("rm_type", rm_type || "Ingot");
  fd.append("material_type", material_type || "Carbon Steel");
  return apiFetch("/api/run", { method: "POST", body: fd });
}

export async function fetchExamples() {
  return apiFetch("/api/examples", { method: "GET" });
}

export function downloadExcel(token) {
  const url = `${BASE}/api/download/${encodeURIComponent(token)}`;
  window.location.href = url;
}
