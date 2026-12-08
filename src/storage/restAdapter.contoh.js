import { KeyTidakDitemukan } from "./contract";

/**
 * =============================================================================
 *  CONTOH ADAPTER — REST API
 * =============================================================================
 * File ini TIDAK dipakai aplikasi. Isinya contoh kerangka untuk menulis adapter
 * sendiri ketika backend sudah diputuskan.
 *
 * Yang dibutuhkan dari sisi server hanya tiga endpoint terhadap satu tabel
 * dengan dua kolom: key (teks, unik) dan value (teks panjang).
 *
 *   GET    /api/storage/:key   -> 200 { value } | 404 kalau belum ada
 *   PUT    /api/storage/:key   -> body { value }
 *   DELETE /api/storage/:key
 *
 * Cara memakainya: salin file ini jadi restAdapter.js, sesuaikan URL dan cara
 * autentikasinya, lalu di main.jsx ganti
 *
 *   import { browserAdapter } from "./storage/browserAdapter";
 *   installStorage(browserAdapter);
 *
 * menjadi
 *
 *   import { restAdapter } from "./storage/restAdapter";
 *   installStorage(restAdapter);
 *
 * Tidak ada file lain yang perlu diubah.
 * =============================================================================
 */

const BASE = import.meta.env.VITE_API_URL || "/api/storage";

function url(key) {
  return `${BASE}/${encodeURIComponent(key)}`;
}

// Sesuaikan dengan cara autentikasi yang dipakai nanti (token, cookie sesi, dll).
function headers() {
  return { "Content-Type": "application/json" };
}

export const restAdapter = {
  async get(key, shared = false) {
    const r = await fetch(url(key), { headers: headers() });
    // Wajib: key yang belum ada harus melempar, bukan mengembalikan null.
    if (r.status === 404) throw new KeyTidakDitemukan(key);
    if (!r.ok) throw new Error(`Gagal membaca "${key}": HTTP ${r.status}`);
    const data = await r.json();
    return { key, value: data.value, shared };
  },

  async set(key, value, shared = false) {
    const r = await fetch(url(key), {
      method: "PUT",
      headers: headers(),
      body: JSON.stringify({ value }),
    });
    if (!r.ok) throw new Error(`Gagal menyimpan "${key}": HTTP ${r.status}`);
    return { key, value, shared };
  },

  async delete(key, shared = false) {
    const r = await fetch(url(key), { method: "DELETE", headers: headers() });
    if (!r.ok && r.status !== 404) {
      throw new Error(`Gagal menghapus "${key}": HTTP ${r.status}`);
    }
    return { key, deleted: true, shared };
  },
};
