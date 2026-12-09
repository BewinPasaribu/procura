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

  // ---- Terjemahan lengkap antarmuka ----
  "Ambil Barang": "Withdraw Items",
  "Memuat daftar barang...": "Loading items...",
  "Coba Lagi": "Try Again",
  "Barang yang diambil": "Item withdrawn",
  "— Pilih barang —": "— Select an item —",
  "Nama pengambil": "Collected by",
  "Nama Anda": "Your name",
  "Keperluan (opsional)": "Purpose (optional)",
  "Mis. pemakaian ruang kemas": "e.g. packaging room use",
  "Pengambilan Terakhir": "Recent Withdrawals",
  "Pilih Departemen": "Select Department",
  "Sudah termasuk dalam Total Anggaran & Total Realisasi di atas — rincian per perjalanan ada di tab Perjalanan Dinas": "Already included in Total Budget & Total Spend above — per-trip detail is in the Business Travel tab",
  ", lalu catat pengeluarannya di tab": ", then record the spending in the",
  "Anggaran Dinas (1 Tahun)": "Travel Budget (full year)",
  "Terpakai": "Used",
  "% Anggaran Dinas Terpakai": "% of Travel Budget Used",
  "Monitoring Stok": "Stock Monitoring",
  "Berjalan lintas tahun — rinciannya ada di tab Stok": "Carries across years — detail is in the Stock tab",
  "Jenis Barang": "Item Types",
  "Stok Aman": "In Stock",
  "Perlu Order": "Reorder Needed",
  "Habis": "Out of Stock",
  "Tren Anggaran, Realisasi & Net Sales": "Budget, Spend & Net Sales Trend",
  "Realisasi vs Anggaran per Bulan": "Spend vs Budget by Month",
  "BULAN INI": "THIS MONTH",
  "🟡 Kuning mulai dari": "🟡 Amber from",
  "🔴 Merah mulai dari": "🔴 Red from",
  "dari persentase pemakaian anggaran bulanan": "of monthly budget usage",
  "Jabatan penandatangan (untuk laporan Excel & PDF)": "Signatory titles (for Excel & PDF reports)",
  "Dibuat Oleh": "Prepared By",
  "Diketahui Oleh": "Reviewed By",
  "Disetujui Oleh": "Approved By",
  "Usulan Anggaran Calendarized": "Calendarized Budget Plan",
  "Maksimal biaya yang boleh dikeluarkan tiap bulan, per akun/kebutuhan": "Monthly spending ceiling, per account and category",
  "Akun": "Account",
  "Mata Anggaran": "Budget Line",
  "Nama kebutuhan": "Category name",
  "anggaran tahunan ÷ 12": "annual budget ÷ 12",
  "Penjualan bersih tiap bulan, dipakai untuk hitung rasio realisasi terhadap net sales": "Monthly net sales, used to compute spend as a percentage of sales",
  "Anggaran Perjalanan Dinas": "Business Travel Budget",
  "Masukkan total anggaran dinas": "Enter the annual travel budget",
  "Sudah Terpakai": "Already Used",
  "Input & Kelola Pembelian Barang": "Record & Manage Purchases",
  "Dikelompokkan per bulan. Klik ikon": "Grouped by month. Click the",
  "✎ Edit": "✎ Edit",
  "di baris barang untuk ubah vendor, No. Receipt, atau data lain — meski barang sudah diterima.": "icon on a row to change the vendor, receipt number, or anything else — even after the goods have arrived.",
  "Alasan penolakan (wajib diisi)": "Reason for rejection (required)",
  "cth. Anggaran bulan ini sudah terpakai penuh": "e.g. this month's budget is fully committed",
  "Tambah barang baru": "Add a purchase",
  "Nama barang": "Item name",
  "Nama vendor": "Vendor name",
  "Harga/pcs": "Unit price",
  "No. PR": "PR No.",
  "No. PO": "PO No.",
  "Total:": "Total:",
  "(No. Receipt bisa diisi belakangan langsung di tabel)": "(the receipt number can be filled in later, directly in the table)",
  "Cari nama barang, vendor, No. PR / PO / Receipt...": "Search item, vendor, PR / PO / receipt number...",
  "Hapus pencarian": "Clear search",
  "Ditemukan": "Found",
  "Tidak ada barang yang cocok dengan \"": "No items match \"",
  "Urutkan:": "Sort:",
  "Barang & Vendor": "Item & Vendor",
  "Jumlah × Harga": "Qty × Price",
  "Diterima": "Received",
  "Menunggu": "Pending",
  "Edit barang": "Edit item",
  "Hapus barang": "Delete item",
  "Anggaran Perjalanan Dinas Setahun": "Annual Business Travel Budget",
  "Pemakaian anggaran": "Budget used",
  "Catat Perjalanan Dinas Baru": "Record a Business Trip",
  "Nama pegawai": "Employee name",
  "Tujuan (kota/lokasi)": "Destination (city/site)",
  "Biaya": "Cost",
  "Belum ada perjalanan dinas dicatat untuk tahun ini.": "No business trips recorded for this year yet.",
  "Nama Pegawai": "Employee",
  "Tujuan": "Destination",
  "Keperluan": "Purpose",
  "Link Khusus Operator": "Operator Link",
  "Monitoring Stok Barang": "Stock Monitoring",
  "Tentukan dulu tanggal mulai stok dipantau": "Set the date stock monitoring starts",
  "sebelum": "before",
  "Mulai Pantau Stok Dari": "Monitor Stock From",
  "Ubah tanggal": "Change date",
  "Posisi Stok": "Stock Position",
  "Cari barang": "Search items",
  "Isi per Kemasan": "Units per Pack",
  "Dari Receipt": "From Receipts",
  "Stok Awal": "Opening Stock",
  "Keluar": "Out",
  "Sisa": "On Hand",
  "Stok Minimum": "Reorder Point",
  "Hapus stok awal & pengambilan barang ini": "Delete this opening stock and its withdrawals",
  "= otomatis dari pembelian yang No. Receipt-nya sudah diisi ·": "= taken automatically from purchases that have a receipt number ·",
  "belum dihitung masuk stok": "not yet counted into stock",
  "Buka tab Pembelian →": "Open the Purchases tab →",
  "Semua pembelian sudah punya No. Receipt.": "Every purchase has a receipt number.",
  "Tgl Beli": "Purchased",
  "Petugas (opsional)": "Handled by (optional)",
  "Ambil Barang dari Stok": "Withdraw from Stock",
  "Pilih barang": "Select an item",
  "Jumlah yang diambil otomatis mengurangi sisa stok.": "The quantity withdrawn is deducted from stock automatically.",
  "Riwayat Keluar Masuk Barang": "Stock Movement History",
  "Belum ada mutasi barang.": "No stock movements yet.",
  "Jenis": "Type",
  "Barang": "Item",
  "Vendor / Nama": "Vendor / Name",
  "Dihapus dengan mengosongkan No. Receipt di tab Pembelian": "Removed by clearing the receipt number in the Purchases tab",
  "Request Pembelian": "Purchase Requests",
  "Ajukan permintaan pembelian barang — tim Pembelian akan meninjau dan menyetujui atau menolaknya.": "Submit a purchase request — the purchasing team will review and approve or reject it.",
  "Ajukan Request Baru": "Submit a Request",
  "Nama produk yang ingin dibeli": "Item you want purchased",
  "Nama SPV/Pemohon (opsional)": "Requested by (optional)",
  "Batalkan request": "Cancel request",
  "Alasan ditolak:": "Reason for rejection:",
  "Forecast Rencana Pembelian Barang": "Purchasing Forecast",
  "Kenaikan harga/th": "Annual price increase",
  "belum ikut dihitung untuk tren": "not yet counted towards the trend",
  "masih berjalan. Bulan": "still in progress. Month",
  "ditaksir dari pola bulan yang sama tahun lalu": "estimated from the same months last year",
  "Kategori Budget": "Budget Category",
  "mis. Perlengkapan Pabrik": "e.g. Plant Supplies",
  "mis. 52440003": "e.g. 52440003",
  "input dulu di tab Pembelian": "record some purchases first",
  "Item Terdeteksi": "Items Detected",
  "Tahun Data Historis": "Years of History",
  "Vendor Utama": "Main Vendor",
  "Rata² Qty/Tahun": "Avg Qty/Year",
  "Tren": "Trend",
  "Prediksi Qty": "Forecast Qty",
  "Estimasi Biaya": "Estimated Cost",
  "· diproyeksikan jadi": "· projected to",
  "Ringkasan Eksekutif — Quality & Operational Div Head": "Executive Summary — Division Overview",
  "Total Realisasi Gabungan (Pharma + Kosmetik)": "Combined Total Spend (both departments)",
  "Perbandingan Total Realisasi": "Total Spend Comparison",
  "Grafik Perbandingan Kinerja": "Performance Comparison",
  "Anggaran vs Realisasi (YTD)": "Budget vs Spend (YTD)",
  "% Terpakai YTD": "% Used YTD",
  "Rasio Realisasi terhadap Net Sales": "Spend as % of Net Sales",
  "Rata-rata Gabungan (Pharma Non Pharma + Kosmetik)": "Combined Average (both departments)",
  "Rata-rata sederhana dari kedua departemen — (Pharma + Kosmetik) ÷ 2": "Simple average of the two departments — (A + B) ÷ 2",
  "Edit Barang": "Edit Item",
  "Nama Vendor": "Vendor Name",
  "cth. PT Sumber Jaya": "e.g. Alfa Supply Co.",
  "Harga per pcs": "Unit Price",
  "No. Receipt": "Receipt No.",
  "Isi kalau barang sudah diterima": "Fill in once the goods have arrived",
  "Tanggal Diterima": "Date Received",
  "Isi tanggal hari ini": "Use today's date",
  "Penghematan (YTD s/d Desember)": "Saving (YTD)",
  "% Terpakai YTD (s/d Desember)": "% Used (YTD)",

  // ---- Gelombang kedua: teks multi-baris, grafik, notifikasi ----
  "Anggaran Setahun": "Annual Budget",
  "Anggaran setahun & rinciannya. Ikut dihitung di Dashboard, tidak ikut di Forecast.": "Annual budget and its detail. Counted in the Dashboard, excluded from Forecast.",
  "Barang masuk otomatis dari No. Receipt di tab Pembelian. Stok berjalan terus lintas tahun.": "Goods enter stock automatically from receipt numbers in the Purchases tab. Stock carries across years.",
  "Belum ada baris anggaran. Klik \"Tambah Baris\" untuk mulai input.": "No budget lines yet. Click \"Add Row\" to start.",
  "Belum ada riwayat pembelian sama sekali — forecast baru bisa dihitung setelah ada data pembelian minimal 1 tahun.": "No purchase history at all — a forecast needs at least one year of purchase data.",
  "Buka tab Stok →": "Open the Stock tab →",
  "Dipakai sekali saat mulai (hasil hitung fisik gudang), dan sewaktu-waktu untuk mengoreksi selisih hasil opname. Penerimaan barang harian tidak perlu diinput di sini.": "Used once at the start (from a physical count), and occasionally to correct a discrepancy. Day-to-day goods receipts do not need to be entered here.",
  "Disetujui — sudah masuk ke form pembelian di tab Pembelian.": "Approved — already added to the purchase form in the Purchases tab.",
  "Halaman ini khusus untuk mencatat pengambilan barang. Kalau ada barang yang salah catat, hubungi admin — pembetulan dilakukan dari aplikasi utama.": "This page only records item withdrawals. If something is recorded wrongly, contact the admin — corrections are made from the main application.",
  "Kirim link ini ke operator. Yang terbuka hanya form ambil barang — anggaran, pembelian, dan menu lain tidak kelihatan. Setiap pengambilan langsung mengurangi stok di sini.": "Send this link to operators. It opens the withdrawal form only — budget, purchasing, and every other menu stay hidden. Each withdrawal reduces stock here immediately.",
  "Link ini khusus departemen yang sedang dibuka. Siapa pun yang punya link bisa mencatat pengambilan, jadi bagikan hanya ke operator yang berhak.": "This link is specific to the department currently open. Anyone holding it can record withdrawals, so share it only with authorised operators.",
  "Mulai Pantau Stok": "Start Monitoring",
  "Simpan Perubahan": "Save Changes",
  "Tidak ada barang yang cocok dengan pencarian.": "No items match your search.",
  "← Tampilkan halaman Pilih Departemen": "← Back to department selection",
  "Tambah Baris": "Add Row",
  "Tambah Barang": "Add Item",
  "Sisa Anggaran": "Remaining",
  "Melebihi Anggaran": "Over Budget",
  "Bulan Berjalan": "Current Month",
  "Sisa Stok": "Stock On Hand",
  "Stok Awal/Opname": "Opening / Count",
  "Stok awal / opname": "Opening / count",
  "Masuk dari Receipt": "In from Receipts",
  "Diambil (Operator)": "Withdrawn (Operator)",
  "Harga Satuan": "Unit Price",
  "Harga Terakhir": "Last Price",
  "Jumlah Perjalanan": "Trips",
  "Jumlah Transaksi Pembelian": "Purchase Transactions",
  "Anggaran Dinas Setahun": "Annual Travel Budget",
  "Nama Barang A-Z": "Item A–Z",
  "Nama Barang Z-A": "Item Z–A",
  "Persentase Terpakai": "Percentage Used",
  "% Hemat": "% Saved",
  "% Terpakai YTD (Anggaran vs Realisasi)": "% Used YTD (Budget vs Spend)",
  "Rata-rata Gabungan": "Combined Average",
  "Ringkasan": "Summary",
  "Ringkasan Eksekutif": "Executive Summary",
  "Forecast Otomatis": "Automatic Forecast",
  "Kenaikan harga per tahun": "Annual price increase",
  "Barang Sudah Diterima (ada No. Receipt)": "Goods Received (receipt number present)",
  "Barang Menunggu Penerimaan": "Goods Awaiting Receipt",
  "Belum ada barang di stok. Isi stok awal hasil opname di bawah, lalu isi No. Receipt di tab Pembelian setiap barang datang.": "No items in stock yet. Enter the opening count below, then fill in a receipt number in the Purchases tab as goods arrive.",
  "Belum ada perjalanan dinas dicatat": "No business trips recorded",
  "Belum ada anggaran diinput untuk tahun ini — mulai isi di tab Anggaran ya.": "No budget entered for this year yet — start in the Budget tab.",
  "Belum diterima dulu": "Not received yet",
  "(barang dihapus)": "(item deleted)",
  "Perjalanan Dinas (anggaran tahunan ÷ 12)": "Business Travel (annual budget ÷ 12)",
  "Gagal menyimpan. Coba lagi.": "Could not save. Please try again.",
  "Isi nama pengambil dulu": "Enter who is collecting first",
  "Jumlah harus lebih dari 0": "Quantity must be greater than 0",
  "Pilih barangnya dulu": "Select an item first",
  "Minus — cek data": "Negative — check the data",
  "Aman": "In stock",
  "Tanggal terbaru": "Newest first",
  "Tanggal terlama": "Oldest first",
  "Total tertinggi": "Highest total",
  "Total terendah": "Lowest total",
  "Vendor A-Z": "Vendor A–Z",
  "Habis": "Out of stock",
  "Perlu Order": "Reorder needed",
  "Halo! Begini ringkasan anggaran produksi tahun {tahun}": "Here is your {tahun} production budget summary",
  "Belum ada barang yang diinput untuk tahun {tahun}.": "No purchases recorded for {tahun} yet.",
  "Belum ada request pembelian yang diajukan untuk tahun {tahun}.": "No purchase requests submitted for {tahun} yet.",
  "Total biaya perjalanan dinas untuk satu tahun ({tahun}). Ikut dihitung di Dashboard bersama anggaran barang (dibagi rata 12 bulan), tapi tidak ikut di Forecast.": "Total business travel cost for the year ({tahun}). Counted in the Dashboard alongside the goods budget (spread evenly over 12 months), but excluded from Forecast.",
  "⚠️ Anggaran perjalanan dinas {tahun} belum diisi — isi dulu di kolom Anggaran {tahun} di atas supaya sisa anggaran bisa terhitung.": "⚠️ The {tahun} travel budget is empty — fill in the Budget {tahun} field above so the remaining balance can be calculated.",
  "Pembelian lama di sistem ini barangnya sudah terlanjur datang dan sebagian sudah terpakai, tapi pengambilannya tidak pernah tercatat. Kalau semuanya ikut dihitung masuk, sisa stok akan jauh lebih besar daripada kenyataan di gudang.": "Goods from older purchases already arrived and were partly used, but those withdrawals were never recorded. Counting all of them as incoming would leave stock far higher on screen than it is in the store room.",
  "Jadi tentukan satu tanggal sebagai garis mulai. Pembelian sebelum tanggal itu diabaikan, dan stok awalnya Anda isi sekali dari hasil hitung fisik (opname).": "So pick one date as the starting line. Purchases before it are ignored, and you enter the opening balance once from a physical count.",
  "Prediksi otomatis dari pola pembelian tahun-tahun sebelumnya — bukan anggaran, murni rencana barang apa saja yang kemungkinan perlu dibeli. Perjalanan dinas tidak ikut dihitung di sini.": "Projected automatically from previous years' buying patterns — not a budget, simply a plan of what is likely to be needed. Business travel is excluded here.",
  "Kabar baik! Sejauh ini (s/d {bulan}) pengeluaran masih hemat {persen}% dari anggaran tahun berjalan.": "Good news — spending through {bulan} is {persen}% under the budget for the year so far.",
  "% Terpakai YTD (s/d {bulan})": "% Used YTD (through {bulan})",
  "Rincian pengeluarannya dicatat di tab Perjalanan Dinas — tiap pengeluaran otomatis mengurangi sisa anggaran di atas. Pos ini ikut dihitung di Dashboard, tapi tidak ikut di Forecast.": "Individual trips are recorded in the Business Travel tab — each one reduces the remaining balance above. This line is counted in the Dashboard but excluded from Forecast.",
  "Angka ini juga bisa diubah dari tab Anggaran. Setiap pengeluaran di bawah otomatis mengurangi sisa anggaran.": "This figure can also be changed from the Budget tab. Every trip recorded below reduces the remaining balance.",
  "Biaya yang dicatat otomatis mengurangi sisa anggaran dinas tahun {tahun}.": "Costs recorded here reduce the remaining {tahun} travel budget automatically.",
  "{jumlah} pembelian belum punya No. Receipt": "{jumlah} purchases have no receipt number yet",
  "Barang-barang ini belum dihitung masuk stok. Begitu barangnya datang, isi No. Receipt-nya di tab Pembelian — stok akan bertambah otomatis.": "These items are not counted into stock yet. Once they arrive, fill in the receipt number in the Purchases tab and stock will increase automatically.",
  "Tutup ▲": "Hide ▲",
  "Lihat ▼": "Show ▼",
  "Catatan: Total Anggaran & Total Net Sales di atas adalah jumlah 1 tahun penuh (Jan-Des). Metrik berlabel YTD hanya menghitung bulan yang sudah berjalan (s/d {bulan} — dihitung otomatis dari tanggal hari ini), supaya bulan yang belum terjadi tidak ikut menggeser hasilnya. Semua angka di atas sudah termasuk Perjalanan Dinas (anggaran tahunannya dibagi rata 12 bulan); Forecast tetap tidak memakainya.": "Note: Total Budget and Total Net Sales above are full-year figures (Jan–Dec). Metrics marked YTD count only the months already elapsed (through {bulan}, taken from today's date), so months that have not happened yet do not distort the result. Every figure above includes Business Travel (its annual budget spread evenly over 12 months); Forecast still excludes it.",
  "Anggaran perjalanan dinas belum diisi. Isi di tab Anggaran, lalu catat pengeluarannya di tab Pembelian.": "The travel budget is empty. Set it in the Budget tab, then record spending in the Purchases tab.",
  "Belum ada barang di stok. Buka tab Stok lalu terima barang dari daftar pembelian untuk mulai memantau.": "No items in stock yet. Open the Stock tab and receive goods from the purchase list to start monitoring.",
  "Atur ambang batas alert & penandatangan laporan": "Alert thresholds & report signatories",
  "Catat Perjalanan": "Record Trip",
  "Riwayat Perjalanan Dinas {tahun}": "{tahun} Business Travel History",
  "Perjalanan Dinas {tahun}": "{tahun} Business Travel",
  "{jumlah} diterima": "{jumlah} received",
  "{jumlah} menunggu": "{jumlah} pending",
  "{jumlah} perjalanan": "{jumlah} trips",
  "Perbandingan bulanan sepanjang tahun {tahun}": "Month-by-month comparison across {tahun}",
  "Dari Receipt = otomatis dari pembelian yang No. Receipt-nya sudah diisi · Stok Awal = hasil opname yang Anda input di bawah. Isi Stok Minimum supaya barangnya muncul di peringatan Perlu Order.": "From Receipts = taken automatically from purchases that have a receipt number · Opening Stock = the count you enter below. Set a Reorder Point so the item appears in the reorder warning.",
  "Isi per Kemasan dipakai kalau barang dibeli per kemasan tapi dipakai per satuan kecil — misalnya beli 1 box isi 10 pcs: isi angkanya 10 dan satuannya pcs. Semua angka stok, pengambilan, dan stok minimum memakai satuan kecil itu.": "Units per Pack is for goods bought by the pack but issued individually — buy one box of 10 pieces: enter 10, with the unit set to pieces. Every stock figure, withdrawal, and reorder point then uses that smaller unit.",
  "Masuk": "In",
  "Keluar": "Out",
  "hemat ": "under by ",
  "lebih ": "over by ",
  "Mendekati": "Near limit",
  "Melebihi": "Over budget",
  "dari {nilai}": "of {nilai}",
  "Anggaran {tahun}": "{tahun} Budget",
  "Pilihan kamu akan diingat untuk kunjungan berikutnya — bisa diganti kapan saja lewat tombol departemen di header.": "Your choice is remembered for next time — you can switch any time from the department button in the header.",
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

const Konteks = createContext({ lang: "id", t: (s) => s, tf: (s) => s, setLang: () => {} });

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
  const tf = buatTf(t);

  return <Konteks.Provider value={{ lang, t, tf, setLang }}>{children}</Konteks.Provider>;
}

export const useBahasa = () => useContext(Konteks);

/**
 * Teks berparameter. Kuncinya memakai penanda {nama}, misalnya
 *   tf("Tahun {tahun} ditambahkan", { tahun: 2027 })
 * sehingga susunan kata tiap bahasa bebas berbeda — dalam bahasa Inggris
 * penanda itu bisa berada di awal kalimat, dalam bahasa Indonesia di tengah.
 */
export function buatTf(t) {
  return (kunci, isi = {}) =>
    Object.entries(isi).reduce(
      (teks, [nama, nilai]) => teks.split(`{${nama}}`).join(String(nilai)),
      t(kunci)
    );
}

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
