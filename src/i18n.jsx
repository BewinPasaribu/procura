import { createContext, useContext, useEffect, useRef, useState } from "react";
import { Check, ChevronDown } from "lucide-react";

/**
 * =============================================================================
 *  DUA BAHASA — INDONESIA & INGGRIS
 * =============================================================================
 * Teks sumber aplikasi ini bahasa Indonesia, dan itu sengaja dipertahankan
 * sebagai kunci kamus. Jadi:
 *
 *   t("Pilih departemen untuk melanjutkan")
 *
 * Dalam mode Indonesia, fungsi t() mengembalikan kuncinya apa adanya — tidak
 * ada yang bisa rusak. Dalam mode Inggris, ia mencari terjemahannya di KAMUS,
 * dan kalau belum ada, kuncinya yang dipakai. Akibatnya, teks yang belum
 * diterjemahkan muncul sebagai bahasa Indonesia, bukan sebagai kode aneh
 * seperti "dashboard.title.missing".
 *
 * Cara ini dipilih karena aplikasi ini sudah berjalan dalam bahasa Indonesia
 * lebih dulu. Mengubah seluruh teks menjadi kunci abstrak berisiko memutus
 * tampilan yang sudah dipakai sehari-hari, tanpa memberi manfaat tambahan.
 *
 * Menambah terjemahan = menambah satu baris di KAMUS. Tidak perlu menyentuh
 * kode aplikasi.
 * =============================================================================
 */

export const KAMUS = {
  // ---- Halaman pemilihan departemen ----
  "Pilih departemen untuk melanjutkan": "Choose a department to continue",

  // ---- Kepala halaman ----
  "Export Excel": "Export Excel",
  "Export PDF": "Export PDF",
  "Menyiapkan PDF...": "Preparing PDF...",
  "+ Tambah tahun...": "+ Add year...",
  "Tambah": "Add",
  "Batal": "Cancel",
  "cth. 2027": "e.g. 2027",
  "Ganti departemen": "Switch department",

  // ---- Nama tab ----
  "Dashboard": "Dashboard",
  "Anggaran": "Budget",
  "Pembelian": "Purchases",
  "Perjalanan Dinas": "Business Travel",
  "Stok": "Stock",
  "Request": "Requests",
  "Forecast": "Forecast",

  // ---- Kartu ringkasan di dashboard ----
  "Total Anggaran (1 Tahun)": "Total Budget (full year)",
  "Total Realisasi": "Total Spend",
  "Total Net Sales (1 Tahun)": "Total Net Sales (full year)",
  "Rasio Realisasi terhadap Net Sales (YTD)": "Spend as % of Net Sales (YTD)",
  "Barang Diterima": "Goods Received",
  "Menunggu Receipt": "Awaiting Receipt",
  "Penghematan": "Saving",
  "% Terpakai": "% Used",

  // ---- Istilah yang berulang di banyak tempat ----
  "Nama Barang": "Item",
  "Satuan": "Unit",
  "Harga": "Price",
  "Jumlah": "Quantity",
  "Total": "Total",
  "Tanggal": "Date",
  "Status": "Status",
  "Keterangan": "Notes",
  "Vendor": "Vendor",
  "Dokumen": "Documents",
  "Aksi": "Actions",
  "Simpan": "Save",
  "Hapus": "Delete",
  "Edit": "Edit",
  "Cari": "Search",
  "Semua": "All",
  "Bulan": "Month",
  "Tahun": "Year",
  "Kategori": "Category",
  "Net Sales": "Net Sales",
  "Realisasi": "Spend",
};

const BAHASA_TERSIMPAN = "app-lang";

function bacaBahasaTersimpan() {
  try {
    const v = localStorage.getItem(BAHASA_TERSIMPAN);
    return v === "en" || v === "id" ? v : "id";
  } catch {
    // Beberapa browser memblokir localStorage di mode privat. Bukan alasan
    // untuk menggagalkan aplikasi — cukup kembali ke bahasa Indonesia.
    return "id";
  }
}

const Konteks = createContext({ lang: "id", t: (s) => s, setLang: () => {} });

export function PenyediaBahasa({ children }) {
  const [lang, setLang] = useState(bacaBahasaTersimpan);

  useEffect(() => {
    try {
      localStorage.setItem(BAHASA_TERSIMPAN, lang);
    } catch {
      // Pilihan bahasa tidak tersimpan antar kunjungan; tidak mengganggu.
    }
    document.documentElement.lang = lang;
  }, [lang]);

  const t = (teks) => (lang === "en" ? KAMUS[teks] ?? teks : teks);

  return <Konteks.Provider value={{ lang, t, setLang }}>{children}</Konteks.Provider>;
}

export const useBahasa = () => useContext(Konteks);

/**
 * Memilih salah satu dari dua nilai menurut bahasa aktif. Dipakai untuk teks
 * yang sumbernya bukan kamus, misalnya nama departemen di brand.js.
 */
export function pilih(lang, teksId, teksEn) {
  return lang === "en" && teksEn ? teksEn : teksId;
}

/**
 * Pemilih bahasa. Hanya memuat bahasa yang benar-benar didukung aplikasi —
 * menampilkan pilihan yang tidak mengubah apa pun akan terbaca sebagai cacat.
 */
export const DAFTAR_BAHASA = [
  { kode: "id", nama: "Bahasa Indonesia", pendek: "ID", bendera: "\u{1F1EE}\u{1F1E9}" },
  { kode: "en", nama: "English", pendek: "EN", bendera: "\u{1F1EC}\u{1F1E7}" },
];

/**
 * `ringkas` menampilkan kode dua huruf (ID/EN) menggantikan nama lengkap.
 * Dipakai di kepala halaman: "Bahasa Indonesia" jauh lebih lebar daripada
 * "English", dan selisihnya membuat baris kendali turun ke baris kedua saat
 * bahasa diganti, sehingga seluruh isi halaman ikut melompat. Kode dua huruf
 * lebarnya selalu sama, jadi tata letaknya diam.
 */
export function SaklarBahasa({ gelap = true, ringkas = false }) {
  const { lang, setLang } = useBahasa();
  const [buka, setBuka] = useState(false);
  const wadah = useRef(null);
  const terpilih = DAFTAR_BAHASA.find((b) => b.kode === lang) || DAFTAR_BAHASA[0];

  // Tutup saat diklik di luar, dan saat tombol Esc ditekan.
  useEffect(() => {
    if (!buka) return;
    const klikLuar = (e) => {
      if (wadah.current && !wadah.current.contains(e.target)) setBuka(false);
    };
    const tekanEsc = (e) => {
      if (e.key === "Escape") setBuka(false);
    };
    document.addEventListener("mousedown", klikLuar);
    document.addEventListener("keydown", tekanEsc);
    return () => {
      document.removeEventListener("mousedown", klikLuar);
      document.removeEventListener("keydown", tekanEsc);
    };
  }, [buka]);

  const gayaTombol = gelap
    ? "border-slate-700 bg-slate-800 text-slate-200 hover:bg-slate-700"
    : "border-slate-200 bg-white text-slate-700 hover:bg-slate-50 shadow-sm";

  return (
    <div className="relative inline-block shrink-0" ref={wadah}>
      <style>{`
        @keyframes munculBahasa {
          from { opacity: 0; transform: translateY(-4px); }
          to   { opacity: 1; transform: translateY(0); }
        }
      `}</style>

      <button
        type="button"
        onClick={() => setBuka((v) => !v)}
        aria-haspopup="listbox"
        aria-expanded={buka}
        aria-label={lang === "en" ? "Change language" : "Ganti bahasa"}
        className={`flex items-center gap-1.5 rounded-full border px-2.5 py-1.5 text-xs font-semibold transition-colors ${gayaTombol}`}
      >
        {/* Lebar bendera dipatok: emoji bendera tiap negara tidak sama lebarnya,
            dan selisih beberapa piksel itu ikut menggeser tombol di sebelahnya. */}
        <span aria-hidden="true" className="inline-block w-[1.15em] text-center leading-none">
          {terpilih.bendera}
        </span>
        <span className={ringkas ? "inline-block w-[1.7em] text-center" : ""}>
          {ringkas ? terpilih.pendek : terpilih.nama}
        </span>
        <ChevronDown className={`w-3.5 h-3.5 transition-transform ${buka ? "rotate-180" : ""}`} />
      </button>

      {buka && (
        <div
          role="listbox"
          className="absolute right-0 z-50 mt-2 w-48 overflow-hidden rounded-xl border border-slate-200 bg-white shadow-lg"
          style={{ animation: "munculBahasa 0.14s ease-out" }}
        >
          {DAFTAR_BAHASA.map((b) => {
            const aktif = b.kode === lang;
            return (
              <button
                key={b.kode}
                type="button"
                role="option"
                aria-selected={aktif}
                onClick={() => {
                  setLang(b.kode);
                  setBuka(false);
                }}
                className={`flex w-full items-center gap-2 px-3 py-2 text-left text-sm transition-colors ${
                  aktif
                    ? "font-semibold text-teal-700 bg-teal-50"
                    : "text-slate-700 hover:bg-slate-100"
                }`}
              >
                <span aria-hidden="true">{b.bendera}</span>
                <span className="flex-1">{b.nama}</span>
                {aktif && <Check className="w-4 h-4 text-teal-600" />}
              </button>
            );
          })}
        </div>
      )}
    </div>
  );
}
