/**
 * =============================================================================
 *  DEMO DATA
 * =============================================================================
 * Two full years of invented data, written once on first visit so the app has
 * something to show the moment it opens. Everything here is made up: item
 * names, vendors, people, prices, and sales figures.
 *
 * The data is shaped to exercise the features that are worth looking at:
 *   - two years of purchase history, so Forecast has something to work from
 *   - an item bought only in the earlier year, and one that appears only in
 *     the later year (the case that used to produce #DIV/0! in the export)
 *   - the current year stops at the current month, so "year in progress" is
 *     handled the same way it would be in real use
 *   - stock levels deliberately sitting below, at, and above reorder point
 * =============================================================================
 */

const TAHUN_INI = new Date().getFullYear();
const TAHUN_LALU = TAHUN_INI - 1;
const BULAN_BERJALAN = new Date().getMonth() + 1;

const KATALOG = [
  { nama: "Sarung Tangan Nitril", unit: "box", isi: 1, harga: 95000, vendor: "PT Alfa Supply", bulan: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], qty: 10 },
  { nama: "Masker Sekali Pakai 3 Lapis", unit: "box", isi: 1, harga: 48000, vendor: "PT Alfa Supply", bulan: [1, 3, 5, 7, 9, 11, 12], qty: 12 },
  { nama: "Filter Udara HEPA", unit: "unit", isi: 1, harga: 2750000, vendor: "CV Beta Industri", bulan: [2, 8], qty: 2 },
  { nama: "Tinta Printer Industri", unit: "pcs", isi: 1, harga: 485000, vendor: "PT Gamma Teknik", bulan: [1, 4, 7, 10, 12], qty: 3 },
  { nama: "Kertas Label Termal", unit: "roll", isi: 1, harga: 165000, vendor: "PT Delta Kemas", bulan: [2, 5, 8, 11], qty: 8 },
  { nama: "Pelumas Food Grade 1L", unit: "btl", isi: 1, harga: 320000, vendor: "CV Epsilon Mandiri", bulan: [3, 9], qty: 4 },
  { nama: "Alkohol Teknis 70% 5L", unit: "jerigen", isi: 1, harga: 215000, vendor: "PT Alfa Supply", bulan: [1, 4, 6, 10], qty: 6 },
];

const HANYA_TAHUN_LALU = {
  nama: "Mesin Label Semi Otomatis", unit: "unit", isi: 1, harga: 18500000,
  vendor: "CV Epsilon Mandiri", bulan: [5], qty: 1,
};
const HANYA_TAHUN_INI = {
  nama: "Dispenser Sanitizer Otomatis", unit: "unit", isi: 1, harga: 850000,
  vendor: "PT Gamma Teknik", bulan: [2, 6, 9], qty: 2,
};

const ORANG = ["Andi", "Budi", "Citra", "Dewi", "Eka"];
const KEPERLUAN = ["Pemakaian produksi", "Permintaan ruang kemas", "Pemakaian rutin"];

const PERJALANAN = {
  pharma: [
    { p: "Andi", d: "Surabaya", k: "Audit vendor bahan kemas", a: 4850000, b: 2 },
    { p: "Budi", d: "Semarang", k: "Kualifikasi mesin baru", a: 3900000, b: 4 },
    { p: "Citra", d: "Medan", k: "Pendampingan distributor", a: 6200000, b: 6 },
    { p: "Andi", d: "Bandung", k: "Pelatihan mutu produksi", a: 2450000, b: 8 },
    { p: "Dewi", d: "Makassar", k: "Survei pemasok alternatif", a: 7350000, b: 9 },
    { p: "Citra", d: "Surabaya", k: "Rapat koordinasi produksi", a: 4100000, b: 10 },
  ],
  kosmetik: [
    { p: "Eka", d: "Denpasar", k: "Pameran produk", a: 8200000, b: 3 },
    { p: "Budi", d: "Surabaya", k: "Audit pemasok kemasan", a: 4500000, b: 5 },
    { p: "Eka", d: "Yogyakarta", k: "Pelatihan formulasi", a: 3150000, b: 7 },
    { p: "Budi", d: "Medan", k: "Kunjungan distributor", a: 5600000, b: 9 },
  ],
};

const BARANG_STOK = [
  { n: "Sarung Tangan Nitril", u: "box", min: 20, awal: 14, ambil: [4, 3, 2] },
  { n: "Masker Sekali Pakai 3 Lapis", u: "box", min: 15, awal: 10, ambil: [6, 5, 4] },
  { n: "Filter Udara HEPA", u: "unit", min: 2, awal: 3, ambil: [1, 0, 0] },
  { n: "Tinta Printer Industri", u: "pcs", min: 4, awal: 6, ambil: [2, 1, 1] },
  { n: "Alkohol Teknis 70% 5L", u: "jerigen", min: 6, awal: 24, ambil: [5, 4, 3] },
];

// Angka anggaran dan penjualan di bawah seluruhnya karangan, disusun supaya
// hubungan antar angka di dasbor terbaca wajar: realisasi mendekati anggaran
// menjelang akhir tahun, dan belanja berada di kisaran sepersekian persen
// terhadap penjualan.
const dd = (n) => String(n).padStart(2, "0");

/** Mengembalikan seluruh data demo sebagai pasangan key → nilai (sudah string). */
export function buatDataDemo() {
  const hasil = {};
  const put = (k, v) => (hasil[k] = JSON.stringify(v));

  ["pharma", "kosmetik"].forEach((dep) => {
    const skala = dep === "pharma" ? 1 : 0.6;
    put(`${dep}::years`, [TAHUN_LALU, TAHUN_INI]);

    [TAHUN_LALU, TAHUN_INI].forEach((tahun) => {
      const naik = tahun === TAHUN_INI ? 1.12 : 1;

      put(`${dep}::budget-${tahun}`, {
        categories: [
          {
            id: `c1-${tahun}`, akun: "421", name: "Bahan Penolong Produksi",
            months: [3850000, 4350000, 2550000, 2550000, 2350000, 2550000,
              2950000, 2250000, 2400000, 2450000, 3050000, 3350000]
              .map((v) => Math.round(v * skala * naik)),
          },
          {
            id: `c2-${tahun}`, akun: "428", name: "Perlengkapan & Sparepart",
            months: [980000, 890000, 1180000, 1010000, 900000, 1090000,
              1200000, 940000, 1060000, 1130000, 1220000, 1400000]
              .map((v) => Math.round(v * skala * naik)),
          },
        ],
      });

      put(`${dep}::netsales-${tahun}`, [1150000000, 1540000000, 1520000000, 2220000000,
        2770000000, 1990000000, 1840000000, 2520000000, 3330000000, 2780000000,
        2370000000, 2600000000].map((v) => Math.round(v * skala)));

      const katalog = [...KATALOG];
      if (tahun === TAHUN_LALU) katalog.push(HANYA_TAHUN_LALU);
      if (tahun === TAHUN_INI) katalog.push(HANYA_TAHUN_INI);

      const bulanMaks = tahun === TAHUN_INI ? BULAN_BERJALAN : 12;
      const expenses = [];
      katalog.forEach((k, ki) => {
        k.bulan.filter((b) => b <= bulanMaks).forEach((b) => {
          const qty = Math.max(1, Math.round(k.qty * skala * (tahun === TAHUN_INI ? 1.1 : 1)));
          const harga = Math.round(k.harga * (tahun === TAHUN_INI ? 1.04 : 1));
          // Dua bulan terakhir sengaja belum ada nomor receipt, supaya terlihat
          // bagaimana barang yang belum diterima diperlakukan.
          const diterima = !(tahun === TAHUN_INI && b >= bulanMaks - 1);
          const no = dd(ki * 10 + b);
          expenses.push({
            id: `e-${dep}-${tahun}-${ki}-${b}`,
            date: `${tahun}-${dd(b)}-${dd(5 + (ki % 20))}`,
            name: k.nama, vendor: k.vendor, unit: k.unit,
            price: harga, qty, total: harga * qty,
            prNo: `PR-${tahun}-00${no}`, poNo: `PO-${tahun}-00${no}`,
            receiptNo: diterima ? `RC-${tahun}-00${no}` : "",
            receiptDate: diterima ? `${tahun}-${dd(b)}-${dd(18 + (ki % 8))}` : "",
          });
        });
      });
      put(`${dep}::expenses-${tahun}`, expenses);

      put(`${dep}::requests-${tahun}`, tahun === TAHUN_INI ? [
        { id: `r-${dep}-1`, productName: "Sarung Tangan Nitril", qty: 15, requestedBy: "Budi (SPV Produksi)", requestDate: `${TAHUN_INI}-${dd(bulanMaks)}-04`, status: "pending", rejectReason: "", decidedAt: "" },
        { id: `r-${dep}-2`, productName: "Masker Sekali Pakai 3 Lapis", qty: 20, requestedBy: "Citra (SPV Kemas)", requestDate: `${TAHUN_INI}-${dd(bulanMaks)}-06`, status: "approved", rejectReason: "", decidedAt: `${TAHUN_INI}-${dd(bulanMaks)}-07` },
        { id: `r-${dep}-3`, productName: "Filter Udara HEPA", qty: 4, requestedBy: "Budi (SPV Produksi)", requestDate: `${TAHUN_INI}-${dd(Math.max(1, bulanMaks - 1))}-21`, status: "rejected", rejectReason: "Stok gudang masih cukup sampai kuartal depan", decidedAt: `${TAHUN_INI}-${dd(Math.max(1, bulanMaks - 1))}-22` },
      ] : []);

      const sumber = PERJALANAN[dep];
      const perjalanan = tahun === TAHUN_INI
        ? sumber.filter((t) => t.b <= bulanMaks).map((t, i) => ({
            id: `tv-${dep}-${tahun}-${i}`, date: `${tahun}-${dd(t.b)}-${dd(11 + i)}`,
            person: t.p, destination: t.d, purpose: t.k, amount: t.a,
          }))
        : sumber.slice(0, 3).map((t, i) => ({
            id: `tv-${dep}-${tahun}-${i}`, date: `${tahun}-${dd(t.b)}-${dd(11 + i)}`,
            person: t.p, destination: t.d, purpose: t.k, amount: Math.round(t.a * 0.92),
          }));
      put(`${dep}::travel-${tahun}`, { budget: Math.round(48000000 * skala), expenses: perjalanan });
    });

    // Stok berlaku lintas tahun, satu dokumen per bagian. Barang masuk otomatis
    // dari pembelian yang sudah punya nomor receipt; yang disimpan di sini hanya
    // stok awal hasil opname dan pengambilan barang.
    const mulaiStok = `${TAHUN_INI}-${dd(Math.max(1, BULAN_BERJALAN - 3))}-01`;
    const items = [];
    const moves = [];
    BARANG_STOK.forEach((b, i) => {
      const id = `stk-${dep}-${i}`;
      items.push({ id, name: b.n, unit: b.u, minStock: Math.max(1, Math.round(b.min * skala)) });
      const awal = Math.max(0, Math.round(b.awal * skala));
      if (awal > 0) {
        moves.push({
          id: `mv-${dep}-${i}-awal`, type: "in", itemId: id, date: mulaiStok,
          qty: awal, party: ORANG[0], note: `Stok awal opname ${mulaiStok}`, expenseId: null,
        });
      }
      b.ambil.forEach((q, k) => {
        const qty = Math.max(0, Math.round(q * skala));
        if (qty <= 0) return;
        const bln = Math.max(1, BULAN_BERJALAN - 3 + k);
        moves.push({
          id: `mv-${dep}-${i}-out${k}`, type: "out", itemId: id,
          date: `${TAHUN_INI}-${dd(bln)}-${dd(12 + k * 3)}`, qty,
          party: ORANG[(i + k) % ORANG.length], note: KEPERLUAN[k % KEPERLUAN.length],
          expenseId: null,
        });
      });
    });
    put(`${dep}::stock`, { items, movements: moves, startDate: mulaiStok });

    put(`${dep}::settings`, { yellowPct: 70, redPct: 90 });
  });

  return hasil;
}
