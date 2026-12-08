import { KeyTidakDitemukan } from "./contract";
import { buatDataDemo } from "../demo/seed";

/**
 * =============================================================================
 *  DEMO STORAGE ADAPTER
 * =============================================================================
 * Same three methods as any other adapter, with one addition: on the very first
 * visit it fills storage with two years of invented data, so the app has
 * something to show immediately instead of opening empty.
 *
 * Everything after that is ordinary localStorage — whatever the visitor edits
 * is kept, and nothing leaves the browser. Clearing site data, or the "reset
 * demo" control in the app footer, puts the sample data back.
 *
 * In a real deployment this file is replaced by an adapter pointing at a real
 * backend. See contract.js — three methods, nothing else to change.
 * =============================================================================
 */

const PREFIX = "procura::";
const PENANDA = PREFIX + "__demo_v3";

function isiDataDemo() {
  if (localStorage.getItem(PENANDA)) return;
  const data = buatDataDemo();
  Object.entries(data).forEach(([k, v]) => localStorage.setItem(PREFIX + k, v));
  localStorage.setItem(PENANDA, "1");
}

/** Mengosongkan data demo dan mengisinya ulang. Dipanggil tombol reset. */
export function resetDemo() {
  Object.keys(localStorage)
    .filter((k) => k.startsWith(PREFIX))
    .forEach((k) => localStorage.removeItem(k));
  isiDataDemo();
}

export const demoAdapter = {
  async get(key, shared = false) {
    const isi = localStorage.getItem(PREFIX + key);
    if (isi === null) throw new KeyTidakDitemukan(key);
    return { key, value: isi, shared };
  },
  async set(key, value, shared = false) {
    localStorage.setItem(PREFIX + key, value);
    return { key, value, shared };
  },
  async delete(key, shared = false) {
    localStorage.removeItem(PREFIX + key);
    return { key, deleted: true, shared };
  },
};

// Data demo harus sudah ada sebelum aplikasi membaca apa pun.
isiDataDemo();
