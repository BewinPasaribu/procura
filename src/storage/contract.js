/**
 * =============================================================================
 *  KONTRAK PENYIMPANAN
 * =============================================================================
 * Seluruh aplikasi menyimpan dan membaca data lewat satu pintu: `window.storage`.
 * Tidak ada satu baris pun di BudgetTracker.jsx yang tahu data itu disimpan di
 * mana — Firestore, REST API, PostgreSQL, Oracle, atau file lokal sama saja.
 *
 * Artinya: untuk mengganti backend, TIDAK ADA kode aplikasi yang perlu disentuh.
 * Cukup tulis satu adapter yang memenuhi kontrak di bawah, lalu pasang lewat
 * installStorage() di main.jsx.
 *
 * -----------------------------------------------------------------------------
 * BENTUK ADAPTER
 * -----------------------------------------------------------------------------
 * Adapter adalah objek dengan tiga method. Ketiganya async (mengembalikan
 * Promise). Nilai yang disimpan SELALU berupa string — aplikasi sendiri yang
 * melakukan JSON.stringify / JSON.parse, jadi backend cukup memperlakukannya
 * sebagai teks biasa.
 *
 *   await get(key, shared)
 *     -> { key, value, shared }   value = string yang dulu disimpan
 *     -> HARUS THROW kalau key belum pernah ada
 *
 *   await set(key, value, shared)
 *     -> { key, value, shared }
 *
 *   await delete(key, shared)
 *     -> { key, deleted: true, shared }
 *
 * -----------------------------------------------------------------------------
 * ATURAN YANG PALING MUDAH TERLEWAT
 * -----------------------------------------------------------------------------
 * get() WAJIB melempar error kalau key tidak ditemukan — bukan mengembalikan
 * null atau undefined. Aplikasi sengaja membungkus setiap get() dengan
 * try/catch dan memakai error itu sebagai tanda "data belum ada, pakai nilai
 * awal". Adapter yang mengembalikan null akan membuat aplikasi mengira ada
 * data kosong dan berpotensi menimpa data yang sebenarnya masih ada.
 *
 * -----------------------------------------------------------------------------
 * BENTUK KEY YANG DIPAKAI APLIKASI
 * -----------------------------------------------------------------------------
 * Hampir semua key diawali id departemen, supaya data antar departemen tidak
 * bercampur:
 *
 *   <departemen>::budget-<tahun>      anggaran per kategori per bulan
 *   <departemen>::expenses-<tahun>    daftar pembelian
 *   <departemen>::netsales-<tahun>    net sales per bulan
 *   <departemen>::travel-<tahun>      anggaran dan realisasi perjalanan dinas
 *   <departemen>::requests-<tahun>    daftar permintaan barang
 *   <departemen>::stock               master barang dan pergerakan stok
 *   <departemen>::stock-issues        pengambilan barang oleh operator
 *   <departemen>::years               daftar tahun yang punya data
 *   <departemen>::settings            ambang warna dan isian kop form
 *   lastDepartment                    departemen terakhir yang dibuka (global)
 *
 * Key hanya berisi huruf, angka, "-", dan "::". Kalau backend melarang salah
 * satu karakter itu (Firestore melarang "/", sebagian sistem file melarang ":"),
 * lakukan penyesuaian DI DALAM adapter, bukan di aplikasi.
 *
 * -----------------------------------------------------------------------------
 * PARAMETER `shared`
 * -----------------------------------------------------------------------------
 * Parameter ketiga menandai data milik bersama (true) atau milik pengguna
 * (false). Selama aplikasi belum punya login, nilainya diteruskan apa adanya
 * dan adapter boleh mengabaikannya. Begitu login dipasang, adapter-lah yang
 * memisahkan penyimpanan berdasarkan nilai ini — sekali lagi, tanpa mengubah
 * kode aplikasi.
 *
 * -----------------------------------------------------------------------------
 * UKURAN DATA
 * -----------------------------------------------------------------------------
 * Satu key bisa memuat beberapa ratus kilobyte (daftar pembelian satu tahun
 * untuk departemen yang ramai). Backend yang dipilih harus sanggup menyimpan
 * nilai teks sebesar itu dalam satu baris atau satu dokumen.
 * =============================================================================
 */

/**
 * Memasang adapter sebagai `window.storage`.
 *
 * Harus dipanggil SEBELUM aplikasi di-render, karena BudgetTracker memanggil
 * window.storage di useEffect pertamanya.
 */
export function installStorage(adapter) {
  const kurang = ["get", "set", "delete"].filter(
    (m) => typeof adapter?.[m] !== "function"
  );
  if (kurang.length) {
    throw new Error(
      `Adapter penyimpanan tidak lengkap, method berikut belum ada: ${kurang.join(", ")}. ` +
        `Lihat kontraknya di src/storage/contract.js`
    );
  }
  window.storage = {
    get: (key, shared = false) => adapter.get(key, shared),
    set: (key, value, shared = false) => adapter.set(key, value, shared),
    delete: (key, shared = false) => adapter.delete(key, shared),
  };
}

/**
 * Error standar untuk key yang tidak ditemukan. Adapter boleh memakai ini
 * supaya pesan errornya seragam, tapi error apa pun diterima — yang penting
 * get() melempar, bukan mengembalikan nilai kosong.
 */
export class KeyTidakDitemukan extends Error {
  constructor(key) {
    super(`Key not found: ${key}`);
    this.name = "KeyTidakDitemukan";
    this.key = key;
  }
}
