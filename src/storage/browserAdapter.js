import { KeyTidakDitemukan } from "./contract";

/**
 * =============================================================================
 *  ADAPTER BAWAAN — PENYIMPANAN BROWSER
 * =============================================================================
 * Adapter ini memakai localStorage supaya aplikasi bisa langsung dijalankan
 * tanpa backend apa pun: clone, npm install, npm run dev, selesai.
 *
 * UNTUK PENGEMBANGAN DAN UJI COBA SAJA. Batasannya nyata:
 *
 *   - Data tersimpan di browser masing-masing orang, jadi tidak ada yang
 *     dibagikan. Dua orang membuka aplikasi = dua kumpulan data terpisah.
 *   - Hilang kalau cache browser dibersihkan.
 *   - localStorage umumnya dibatasi sekitar 5 MB per domain. Data pembelian
 *     beberapa tahun bisa menembus batas ini.
 *
 * Untuk pemakaian sungguhan, tulis adapter yang menunjuk ke backend pilihan
 * dan pasang di main.jsx. Kontraknya ada di contract.js — hanya tiga method.
 * =============================================================================
 */

const PREFIX = "bpa::";

function peringatanSekali() {
  if (peringatanSekali.sudah) return;
  peringatanSekali.sudah = true;
  console.warn(
    "[storage] Memakai penyimpanan browser (localStorage). Data hanya tersimpan " +
      "di perangkat ini dan tidak dibagikan ke pengguna lain. Ganti adapter di " +
      "src/main.jsx untuk pemakaian sungguhan — lihat src/storage/contract.js."
  );
}

export const browserAdapter = {
  async get(key, shared = false) {
    peringatanSekali();
    const isi = localStorage.getItem(PREFIX + key);
    if (isi === null) throw new KeyTidakDitemukan(key);
    return { key, value: isi, shared };
  },

  async set(key, value, shared = false) {
    peringatanSekali();
    try {
      localStorage.setItem(PREFIX + key, value);
    } catch (e) {
      throw new Error(
        `Gagal menyimpan "${key}" — penyimpanan browser kemungkinan penuh ` +
          `(batasnya sekitar 5 MB). Pindah ke backend sungguhan; lihat ` +
          `src/storage/contract.js. Pesan asli: ${e.message}`
      );
    }
    return { key, value, shared };
  },

  async delete(key, shared = false) {
    localStorage.removeItem(PREFIX + key);
    return { key, deleted: true, shared };
  },
};
