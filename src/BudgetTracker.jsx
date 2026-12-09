import React, { useState, useEffect, useMemo, useCallback } from "react";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import {
  Plus,
  Trash2,
  Download,
  ChevronDown,
  AlertCircle,
  TrendingDown,
  TrendingUp,
  Loader2,
  CheckCircle2,
  AlertTriangle,
  XCircle,
  PackageCheck,
  Clock,
  Pencil,
  X,
  FileText,
  Send,
  Inbox,
  Plane,
  MapPin,
  User,
  Boxes,
  ArrowDownToLine,
  ArrowUpFromLine,
  Search,
} from "lucide-react";
import {
  ResponsiveContainer, ComposedChart, Bar, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, Cell,
} from "recharts";

import { BRAND } from "./brand";
import { useBahasa, SaklarBahasa, pilih } from "./i18n";

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
const MONTHS_FULL = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
function monthName(num) {
  return MONTHS_FULL[num - 1] || `bulan ke-${num}`;
}

function idr(n) {
  const v = Number(n) || 0;
  return "Rp " + v.toLocaleString("id-ID", { maximumFractionDigits: 0 });
}
function num(n) {
  return Number(n) || 0;
}
// Nama barang disamakan (huruf kecil, spasi dirapikan) supaya "Masker  Medis" dan
// "masker medis" tidak dianggap dua barang berbeda.
function normKey(s) {
  return (s || "").trim().toLowerCase().replace(/\s+/g, " ");
}

function uid() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
}
function emptyMonths() {
  return new Array(12).fill(0);
}

// Hitung ringkasan tahunan (per bulan + YTD) dari satu set data mentah — dipakai
// baik oleh dashboard normal (Pharma/Kosmetik) maupun dashboard Quality & Operational
// yang membandingkan dua departemen sekaligus.
// travel = { budget: <angka setahun>, expenses: [...] }. Perjalanan dinas IKUT dihitung
// di semua metrik ini (Total Anggaran, Total Realisasi, % Terpakai, Penghematan,
// Rasio Realisasi terhadap Net Sales) — anggaran tahunannya dibagi rata 12 bulan. Forecast tidak memakai
// fungsi ini sama sekali, jadi dinas tetap tidak masuk forecast.
function computeYearMetrics(budget, expenses, netSales, year, travel) {
  const budgetTotals = emptyMonths();
  (budget?.categories || []).forEach((c) => {
    (c.months || []).forEach((v, i) => { budgetTotals[i] += num(v); });
  });
  const travelMonthlyBudget = num(travel?.budget) / 12;
  if (travelMonthlyBudget > 0) {
    for (let i = 0; i < 12; i++) budgetTotals[i] += travelMonthlyBudget;
  }
  const actualTotals = emptyMonths();
  (expenses || []).forEach((e) => {
    const d = new Date(e.date + "T00:00:00");
    if (!isNaN(d)) actualTotals[d.getMonth()] += num(e.total);
  });
  (travel?.expenses || []).forEach((t) => {
    const d = new Date(t.date + "T00:00:00");
    if (!isNaN(d)) actualTotals[d.getMonth()] += num(t.amount);
  });
  const monthly = MONTHS.map((label, i) => ({
    label,
    monthIdx: i,
    budget: budgetTotals[i],
    actual: actualTotals[i],
    netSales: num((netSales || [])[i]),
  }));

  const now = new Date();
  const cutoffMonthNum = year < now.getFullYear() ? 12 : (year > now.getFullYear() ? 0 : now.getMonth() + 1);
  const effectiveCutoff = cutoffMonthNum > 0 ? cutoffMonthNum : 12;
  const elapsed = monthly.filter((m) => (m.monthIdx + 1) <= effectiveCutoff);

  const budgetYTD = elapsed.reduce((s, m) => s + m.budget, 0);
  const actualYTD = elapsed.reduce((s, m) => s + m.actual, 0);
  const netSalesYTD = elapsed.reduce((s, m) => s + m.netSales, 0);
  const totalRealisasi = monthly.reduce((s, m) => s + m.actual, 0);
  const totalAnggaranFullYear = monthly.reduce((s, m) => s + m.budget, 0);
  const totalNetSalesFullYear = monthly.reduce((s, m) => s + m.netSales, 0);

  // % Terpakai & Ratio: rata-rata dari persentase TIAP BULAN (sama seperti AVERAGEIF di Excel
  // D16/F16) — bukan total-dibagi-total, supaya angkanya sama persis dengan laporan Excel.
  const pctPerMonth = elapsed.map((m) => (m.budget > 0 ? (m.actual / m.budget) * 100 : 0));
  const ratioPerMonth = elapsed.map((m) => (m.netSales > 0 ? (m.actual / m.netSales) * 100 : 0));
  const avgPct = pctPerMonth.length ? pctPerMonth.reduce((s, v) => s + v, 0) / pctPerMonth.length : 0;
  const avgRatio = ratioPerMonth.length ? ratioPerMonth.reduce((s, v) => s + v, 0) / ratioPerMonth.length : 0;

  return {
    monthly,
    effectiveCutoff,
    budgetYTD,
    actualYTD,
    netSalesYTD,
    totalRealisasi,
    totalAnggaranFullYear,
    totalNetSalesFullYear,
    pctTerpakaiYTD: avgPct,
    ratioYTD: avgRatio,
    penghematanYTD: budgetYTD > 0 ? ((budgetYTD - actualYTD) / budgetYTD) * 100 : 0,
  };
}

// ============================================================
// PERHITUNGAN STOK (dipakai bersama oleh aplikasi utama & halaman operator,
// supaya angkanya tidak mungkin berbeda di dua tempat)
// ============================================================

// Penerimaan barang = pembelian yang No. Receipt-nya sudah diisi di tab Pembelian.
function buildPurchaseReceipts(expensesByYear, startDate) {
  const out = [];
  Object.keys(expensesByYear || {}).forEach((y) => {
    (expensesByYear[y] || []).forEach((e) => {
      if (!(e.receiptNo || "").trim()) return;
      const tgl = (e.receiptDate || "").trim() || e.date;
      if (startDate && tgl < startDate) return;
      out.push({
        id: e.id, year: Number(y), date: tgl, name: e.name,
        packUnit: e.unit || "pcs", qty: num(e.qty),
        receiptNo: e.receiptNo, vendor: e.vendor || "",
      });
    });
  });
  return out.sort((a, b) => new Date(b.date) - new Date(a.date));
}

// Posisi stok. Semua angka di sini memakai SATUAN PAKAI (mis. pcs), bukan satuan
// beli (mis. box) — penerimaan dari pembelian dikalikan isi per kemasan dulu.
function buildStockLevels(stockDoc, operatorIssues, purchaseReceipts) {
  const items = (stockDoc && stockDoc.items) || [];
  const movements = (stockDoc && stockDoc.movements) || [];
  const rows = {};

  const touch = (name, unit) => {
    const key = normKey(name);
    if (!rows[key]) {
      rows[key] = {
        key, id: null, name, unit: unit || "pcs", packUnit: "", perPack: 1,
        minStock: 0, fromReceipt: 0, fromOpname: 0, totalOut: 0,
      };
    }
    return rows[key];
  };

  items.forEach((it) => {
    const r = touch(it.name, it.unit);
    r.id = it.id;
    r.name = it.name;
    if (it.unit) r.unit = it.unit;
    r.perPack = Math.max(1, num(it.perPack) || 1);
    r.minStock = num(it.minStock);
  });

  (purchaseReceipts || []).forEach((p) => {
    const r = touch(p.name, p.packUnit);
    r.packUnit = p.packUnit;
    r.fromReceipt += p.qty * r.perPack;
  });

  const itemsById = {};
  items.forEach((it) => { itemsById[it.id] = it; });
  movements.forEach((m) => {
    const it = itemsById[m.itemId];
    if (!it) return;
    const r = touch(it.name, it.unit);
    if (m.type === "in") r.fromOpname += num(m.qty);
    else r.totalOut += num(m.qty);
  });

  // Pengambilan yang dikirim lewat halaman operator (dokumen terpisah)
  (operatorIssues || []).forEach((o) => {
    const r = touch(o.name, o.unit);
    r.totalOut += num(o.qty);
  });

  return Object.values(rows)
    .map((r) => {
      if (!r.packUnit) r.packUnit = r.unit;
      const totalIn = r.fromReceipt + r.fromOpname;
      const onHand = totalIn - r.totalOut;
      // Stok negatif berarti pengambilan melebihi barang yang pernah masuk — biasanya
      // karena No. Receipt dihapus setelah barangnya terlanjur diambil. Ditandai khusus
      // supaya ketahuan dan bisa dibetulkan, bukan disamakan dengan "habis".
      let status = "aman";
      if (onHand < 0) status = "minus";
      else if (onHand === 0) status = "habis";
      else if (r.minStock > 0 && onHand <= r.minStock) status = "order";
      return { ...r, totalIn, onHand, status };
    })
    .sort((a, b) => {
      const rank = { minus: 0, habis: 1, order: 2, aman: 3 };
      if (rank[a.status] !== rank[b.status]) return rank[a.status] - rank[b.status];
      return a.name.localeCompare(b.name, "id");
    });
}

// Forecast rencana pembelian barang (BUKAN anggaran) untuk tahun mendatang, berdasarkan
// pola pembelian riil di tahun-tahun sebelumnya yang sudah ada di sistem.
// Metode: tren tahun-ke-tahun (kalau data ≥2 tahun) + distribusi bulanan mengikuti pola
// historis (musiman) — sederhana, transparan, dan bisa dijelaskan (bukan black-box).
function computeItemForecast(expensesByYear, historicalYears, targetYear, inflationPct = 5, bulanBerjalanDianggapSelesai = false) {
  const itemMap = {};

  historicalYears.forEach((year) => {
    const items = expensesByYear[year] || [];
    items.forEach((e) => {
      const key = (e.name || "").trim().toLowerCase();
      if (!key) return;
      if (!itemMap[key]) {
        itemMap[key] = {
          displayName: e.name.trim(),
          unit: e.unit || "-",
          totalQty: 0,
          totalSpent: 0,
          purchaseCount: 0,
          yearlyQty: {},
          monthlyByYear: {},
          vendors: {},
          lastPrice: 0,
          lastDate: null,
        };
      }
      const item = itemMap[key];
      const qty = num(e.qty);
      item.totalQty += qty;
      item.totalSpent += num(e.total);
      item.purchaseCount += 1;
      item.yearlyQty[year] = (item.yearlyQty[year] || 0) + qty;
      const d = new Date(e.date + "T00:00:00");
      if (!isNaN(d)) {
        if (!item.monthlyByYear[year]) item.monthlyByYear[year] = emptyMonths();
        item.monthlyByYear[year][d.getMonth()] += qty;
      }
      const vendorKey = e.vendor && e.vendor.trim() ? e.vendor.trim() : "-";
      item.vendors[vendorKey] = (item.vendors[vendorKey] || 0) + 1;
      if (!item.lastDate || new Date(e.date) > new Date(item.lastDate)) {
        item.lastDate = e.date;
        item.lastPrice = num(e.price);
        item.unit = e.unit || item.unit;
      }
    });
  });

  const nowYear = new Date().getFullYear();
  const nowMonthNum = new Date().getMonth() + 1; // 1-12
  // Bulan yang sudah TUTUP di tahun berjalan dipakai apa adanya; bulan yang sedang
  // berjalan ditaksir, dan bobot taksirannya menyusut seiring harinya berlalu.
  // Bulan yang dianggap FINAL di tahun berjalan. Normalnya bulan berjalan belum final
  // karena pembeliannya masih bisa bertambah; kalau pengguna menyatakan bulan ini sudah
  // selesai diinput, bulan itu ikut final dan angkanya dipakai apa adanya.
  const bulanTutup = bulanBerjalanDianggapSelesai ? nowMonthNum : nowMonthNum - 1;
  // PENGAMAN: tahun berjalan baru boleh ikut dihitung tren kalau sudah lewat minimal 3 bulan.
  // Menyetahunkan data dari 1-2 bulan saja terlalu rawan meleset (1 transaksi besar bisa
  // bikin proyeksi setahun melonjak jauh), dan bikin angka forecast goyang tiap ada input baru.
  const MIN_MONTHS_FOR_TREND = 3;
  const runningYearTooEarly = nowMonthNum < MIN_MONTHS_FOR_TREND;

  const results = Object.values(itemMap).map((item) => {
    const itemYears = Object.keys(item.yearlyQty).map(Number).sort((a, b) => a - b);
    const firstYear = itemYears[0];
    // Tahun yang dihitung = semua tahun departemen SEJAK barang ini pertama dibeli.
    // Tahun yang terlewat (barang tidak dibeli sama sekali) dihitung sebagai 0, bukan
    // diabaikan — supaya barang yang sudah berhenti dipakai tidak tetap diprediksi
    // seolah-olah masih dibeli rutin. Tahun sebelum barang ini ada tidak ikut dihitung,
    // supaya barang baru tidak dianggap "menurun".
    const spanYears = historicalYears.filter((y) => y >= firstYear).sort((a, b) => a - b);
    const allYearsWithData = spanYears.length ? spanYears : itemYears;
    // Kalau tahun berjalan masih terlalu awal, kesampingkan dulu dari perhitungan tren —
    // pakai tahun-tahun yang sudah lengkap saja sebagai dasar.
    const yearsWithData = runningYearTooEarly
      ? allYearsWithData.filter((y) => y !== nowYear)
      : allYearsWithData;
    const usableYears = yearsWithData.length ? yearsWithData : allYearsWithData; // jaga-jaga kalau jadi kosong
    const numYears = usableYears.length;

    // Tahun yang MASIH BERJALAN (belum genap 12 bulan) datanya "disetahunkan" dulu sebelum
    // dibandingkan ke tahun-tahun yang sudah selesai penuh — supaya tidak salah kelihatan
    // "menurun drastis" padahal cuma karena tahun itu belum selesai.
    // Tahun berjalan ditaksir dengan membandingkan PERIODE YANG SAMA ke tahun lalu
    // (Jan s/d bulan tutup lawan Jan s/d bulan tutup), bukan dikali 12/bulan. Cara ini
    // tahan pada barang musiman: barang yang memang cuma dibeli Q1 tidak ikut diratakan
    // ke 12 bulan. Bulan yang sudah tutup selalu dipakai apa adanya.
    const ytdSum = (y, sampai) => {
      const arr = item.monthlyByYear[y];
      let s = 0;
      if (arr) for (let m = 0; m < sampai; m++) s += arr[m];
      return s;
    };
    const annualizedQty = {};
    let rincianBerjalan = null; // bahan untuk rumus di export Excel
    usableYears.forEach((y) => {
      const raw = item.yearlyQty[y] || 0;
      if (y !== nowYear || bulanTutup <= 0) { annualizedQty[y] = raw; return; }
      const aktualTutup = ytdSum(y, bulanTutup);
      const sisaAktual = raw - aktualTutup;
      const prevFull = item.yearlyQty[y - 1] || 0;
      const prevTutup = ytdSum(y - 1, bulanTutup);
      const prevSisa = prevFull - prevTutup;
      let taksiranSisa;
      if (prevTutup > 0) taksiranSisa = prevSisa * (aktualTutup / prevTutup);
      else taksiranSisa = (aktualTutup / bulanTutup) * (12 - bulanTutup);
      // Pembelian yang SUDAH tercatat di bulan berjalan dipakai apa adanya; taksiran hanya
      // menutupi kekurangannya. Angka nyata tidak pernah dikalahkan taksiran, karena
      // pembelian dalam satu bulan hanya bisa bertambah, tidak berkurang.
      const sisaDipakai = Math.max(sisaAktual, Math.max(0, taksiranSisa));
      annualizedQty[y] = aktualTutup + sisaDipakai;
      rincianBerjalan = { tahun: y, bulanTutup, aktualTutup, sisaAktual, prevFull, prevTutup, prevSisa, taksiranSisa: Math.max(0, taksiranSisa) };
    });

    const avgQtyPerYear = numYears > 0 ? usableYears.reduce((s, y) => s + annualizedQty[y], 0) / numYears : 0;

    let growthRate = 0;
    if (numYears >= 2) {
      const qtys = usableYears.map((y) => annualizedQty[y]);
      const growthRates = [];
      for (let i = 1; i < qtys.length; i++) {
        if (qtys[i - 1] > 0) growthRates.push((qtys[i] - qtys[i - 1]) / qtys[i - 1]);
      }
      growthRate = growthRates.length ? growthRates.reduce((s, v) => s + v, 0) / growthRates.length : 0;
    }
    growthRate = Math.max(-0.5, Math.min(1, growthRate)); // batasi supaya tidak ekstrem

    const lastYearQty = annualizedQty[usableYears[usableYears.length - 1]] || avgQtyPerYear;
    const baseQty = numYears >= 2 ? lastYearQty : avgQtyPerYear;
    const forecastQty = Math.max(0, Math.round(baseQty * (1 + growthRate)));

    // Pola musiman (sebaran per bulan). Tiap bulan dirata-ratakan terhadap JUMLAH TAHUN
    // yang benar-benar sudah melewati bulan itu. Tanpa pembagian ini, tahun berjalan yang
    // baru sampai bulan ke-8 membuat Jan-Agu terlihat jauh lebih "ramai" daripada Sep-Des,
    // padahal Sep-Des cuma belum terjadi — bukan karena memang jarang dibeli.
    const monthlyQtyUsable = emptyMonths();
    const monthObservedYears = emptyMonths();
    usableYears.forEach((y) => {
      const arr = item.monthlyByYear[y];
      for (let m = 0; m < 12; m++) {
        if (arr && (y < nowYear || m + 1 <= bulanTutup)) monthlyQtyUsable[m] += arr[m];
        if (y < nowYear || (y === nowYear && m + 1 <= bulanTutup)) monthObservedYears[m] += 1;
      }
    });
    const avgMonthlyQty = monthlyQtyUsable.map((v, m) => (monthObservedYears[m] > 0 ? v / monthObservedYears[m] : 0));
    const totalMonthlyQty = avgMonthlyQty.reduce((s, v) => s + v, 0);
    // Pembagian sisa pembulatan memakai metode sisa terbesar: tiap bulan dibulatkan ke
    // bawah dulu, lalu sisanya dibagikan satu-satu ke bulan yang pecahannya paling besar.
    // Sebelumnya seluruh sisa ditumpuk ke satu bulan saja, sehingga untuk barang berjumlah
    // kecil satu bulan bisa terlihat dua kali lipat dari bulan lain padahal tidak.
    const exactMonthly = avgMonthlyQty.map((v) =>
      totalMonthlyQty > 0 ? (v / totalMonthlyQty) * forecastQty : forecastQty / 12
    );
    const monthlyForecast = exactMonthly.map((v) => Math.floor(v));
    let sisaBulat = forecastQty - monthlyForecast.reduce((s, v) => s + v, 0);
    // hanya bulan yang memang ada pembeliannya yang boleh kebagian sisa
    const kandidat = exactMonthly
      .map((v, i) => ({ i, frac: v - Math.floor(v), ada: v > 0 }))
      .filter((x) => x.ada)
      .sort((a, b) => b.frac - a.frac);
    let putaran = 0;
    while (sisaBulat > 0 && kandidat.length) {
      monthlyForecast[kandidat[putaran % kandidat.length].i] += 1;
      sisaBulat -= 1;
      putaran += 1;
    }
    // kalau pembulatan ke bawah justru kelebihan (jarang), kurangi dari bulan terbesar
    while (sisaBulat < 0) {
      const maxIdx = monthlyForecast.indexOf(Math.max(...monthlyForecast));
      if (monthlyForecast[maxIdx] <= 0) break;
      monthlyForecast[maxIdx] -= 1;
      sisaBulat += 1;
    }

    const mostCommonVendor = Object.entries(item.vendors).sort((a, b) => b[1] - a[1])[0]?.[0] || "-";

    // Estimasi kenaikan harga: harga terakhir yang tercatat dinaikkan sekian persen per tahun
    // (bunga berbunga) sampai tahun target. Contoh: harga 2025 Rp100.000, inflasi 5%,
    // target 2027 (selisih 2 tahun) -> 100.000 x 1,05^2 = Rp110.250.
    const lastPriceYear = item.lastDate ? new Date(item.lastDate + "T00:00:00").getFullYear() : targetYear;
    const yearsAhead = Math.max(0, targetYear - lastPriceYear);
    const inflationMultiplier = Math.pow(1 + inflationPct / 100, yearsAhead);
    const projectedPrice = item.lastPrice * inflationMultiplier;

    const estimatedCost = forecastQty * projectedPrice;
    const estimatedCostNoInflation = forecastQty * item.lastPrice;
    const trend = growthRate > 0.05 ? "up" : growthRate < -0.05 ? "down" : "stable";
    // Tahun berjalan selalu "belum genap" selama belum berganti tahun — termasuk di
    // bulan Desember, yang dulu keliru dianggap sudah lengkap sejak tanggal 1.
    const currentYearIncomplete = usableYears.includes(nowYear);
    const runningYearExcluded = runningYearTooEarly && allYearsWithData.includes(nowYear) && !usableYears.includes(nowYear);
    // Barang ini tidak dibeli sama sekali di tahun terakhir yang dihitung — kemungkinan
    // sudah tidak dipakai lagi, jadi ditandai supaya bisa dicek manual.
    const lastUsableYear = usableYears[usableYears.length - 1];
    const notPurchasedLastYear = numYears >= 2 && !(item.yearlyQty[lastUsableYear] > 0);

    return {
      name: item.displayName,
      unit: item.unit,
      vendor: mostCommonVendor,
      historicalYears: numYears,
      avgQtyPerYear: Math.round(avgQtyPerYear),
      lastPrice: item.lastPrice,
      lastPriceYear,
      yearsAhead,
      projectedPrice,
      inflationPct,
      growthRatePct: growthRate * 100,
      trend,
      forecastQty,
      monthlyForecast,
      estimatedCost,
      estimatedCostNoInflation,
      targetYear,
      currentYearIncomplete,
      runningYearExcluded,
      notPurchasedLastYear,
      lastUsableYear,
      // Bahan mentah supaya export Excel bisa menampilkan rumus asal-usul angkanya
      tahunDipakai: usableYears,
      qtyPerTahun: usableYears.map((y) => ({ tahun: y, mentah: item.yearlyQty[y] || 0, dipakai: annualizedQty[y] })),
      rincianBerjalan,
      baseQty,
    };
  });

  return results.sort((a, b) => b.estimatedCost - a.estimatedCost);
}

// Ambil data mentah 1 departemen untuk 1 tahun tertentu langsung dari storage (read-only,
// tidak menulis apa pun) — dipakai oleh dashboard Quality & Operational.
async function loadDeptYearData(dep, year) {
  let budget = { categories: [] };
  let expenses = [];
  let netSales = emptyMonths();
  try {
    const b = await window.storage.get(`${dep}::budget-${year}`, false);
    if (b && b.value) budget = JSON.parse(b.value);
  } catch (e) {}
  try {
    const ex = await window.storage.get(`${dep}::expenses-${year}`, false);
    if (ex && ex.value) expenses = JSON.parse(ex.value);
  } catch (e) {}
  try {
    const ns = await window.storage.get(`${dep}::netsales-${year}`, false);
    if (ns && ns.value) netSales = JSON.parse(ns.value);
  } catch (e) {}
  let travel = { budget: 0, expenses: [] };
  try {
    const tv = await window.storage.get(`${dep}::travel-${year}`, false);
    if (tv && tv.value) travel = JSON.parse(tv.value);
  } catch (e) {}
  if (!travel || typeof travel !== "object") travel = { budget: 0, expenses: [] };
  if (typeof travel.budget !== "number") travel.budget = num(travel.budget);
  if (!Array.isArray(travel.expenses)) travel.expenses = [];
  return { budget, expenses, netSales, travel };
}

// Rupiah-formatted text input: stores a raw number, displays with thousand separators
function CurrencyInput({ value, onChange, placeholder, className, compact }) {
  const display = value ? Number(value).toLocaleString("id-ID") : "";
  return (
    <div className={`relative ${className || ""}`}>
      <span className={`pointer-events-none absolute left-2 top-1/2 -translate-y-1/2 text-slate-400 ${compact ? "text-[10px]" : "text-xs"}`}>Rp</span>
      <input
        type="text"
        inputMode="numeric"
        value={display}
        placeholder={placeholder || "0"}
        onChange={(e) => {
          const raw = e.target.value.replace(/[^\d]/g, "");
          onChange(raw ? Number(raw) : 0);
        }}
        className={`w-full text-right border rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500 ${
          compact ? "border-transparent hover:border-slate-200 focus:border-teal-400 pl-6 pr-2 py-1.5 text-xs bg-transparent" : "border-slate-200 pl-8 pr-3 py-2 text-sm"
        }`}
      />
    </div>
  );
}

const DEFAULT_SETTINGS = {
  yellowPct: 70,
  redPct: 90,
  // Isian kop form resmi usulan budget (FM.FA.017.00). Berbeda tiap departemen,
  // jadi disimpan di pengaturan supaya tidak perlu diketik ulang tiap export.
  kategoriBudget: "",
  rcCode: "",
  maCode: "",
  signers: { ...BRAND.signers },
};

// Daftar departemen dan kode RC-nya berasal dari brand.js, supaya identitas
// perusahaan tidak tertanam di kode aplikasi.
const DEPARTMENTS = BRAND.departments.map(({ id, label, labelEn }) => ({ id, label, labelEn }));

// Kode RC yang terisi otomatis di kop form usulan budget kalau kolom RC di
// pengaturan dibiarkan kosong.
const RC_DEFAULT = Object.fromEntries(
  BRAND.departments.filter((d) => d.rc).map((d) => [d.id, d.rc])
);

// ============================================================
// LANDING: PILIH DEPARTEMEN
// ============================================================
// Nama aplikasi dengan efek bergelombang seperti bendera tertiup angin —
// tiap huruf naik-turun bergantian dengan jeda waktu berbeda.
function WavingAppName({ className = "", style }) {
  const letters = BRAND.appName.split("");
  return (
    <span className={`inline-flex ${className}`} style={{ fontFamily: "'Poppins', 'Segoe UI', 'Helvetica Neue', sans-serif", ...style }}>
      <style>{`
        @keyframes appNameWave {
          0%, 100% { transform: translateY(0); }
          50% { transform: translateY(-0.14em); }
        }
      `}</style>
      {letters.map((ch, i) => (
        <span
          key={i}
          style={{
            display: "inline-block",
            animation: "appNameWave 1.9s ease-in-out infinite",
            animationDelay: `${i * 0.13}s`,
          }}
        >
          {ch}
        </span>
      ))}
    </span>
  );
}

function DepartmentLandingScreen({ onSelect }) {
  const { t, lang } = useBahasa();
  const cards = BRAND.departments;
  const toneMap = {
    teal: { bg: "bg-teal-50", ring: "group-hover:ring-teal-300", icon: "bg-teal-500", text: "text-teal-700" },
    violet: { bg: "bg-violet-50", ring: "group-hover:ring-violet-300", icon: "bg-violet-500", text: "text-violet-700" },
    amber: { bg: "bg-amber-50", ring: "group-hover:ring-amber-300", icon: "bg-amber-500", text: "text-amber-700" },
  };

  return (
    <div className="min-h-screen relative overflow-hidden bg-gradient-to-b from-slate-50 to-slate-100 flex items-center justify-center px-4 sm:px-6 py-8 sm:py-12">
      <div
        className="absolute inset-0 bg-no-repeat bg-center pointer-events-none"
        style={{ backgroundImage: `url(${BRAND.background})`, backgroundSize: "45%", opacity: 0.2 }}
      />
      <div className="w-full max-w-3xl relative z-10">
        <div className="flex flex-col items-center text-center mb-10">
          <div className="w-16 h-16 rounded-2xl bg-white shadow-md flex items-center justify-center mb-4">
            <img src={BRAND.logo} alt={BRAND.appName} className="w-11 h-11 object-contain" />
          </div>
          <h1 className="text-4xl">
            <WavingAppName className="font-black tracking-tight" style={{ color: BRAND.primaryColor }} />
          </h1>
          <p className="text-xs text-slate-400 font-semibold uppercase tracking-[0.15em] mt-1">
            {BRAND.appLongName}
          </p>
          <div className="mt-4"><SaklarBahasa gelap={false} /></div>
          <p className="text-slate-500 text-sm mt-4">{t("Pilih departemen untuk melanjutkan")}</p>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          {cards.map((c) => {
            const Icon = c.icon;
            const tone = toneMap[c.color];
            return (
              <button
                key={c.id}
                onClick={() => onSelect(c.id)}
                className={`group text-left bg-white border border-slate-200 rounded-2xl p-5 shadow-sm hover:shadow-lg transition-all ring-2 ring-transparent ${tone.ring}`}
              >
                <div className={`w-11 h-11 rounded-xl ${tone.icon} flex items-center justify-center mb-4`}>
                  <Icon className="w-5 h-5 text-white" />
                </div>
                <p className={`font-bold ${tone.text}`}>{pilih(lang, c.label, c.labelEn)}</p>
                <p className="text-xs text-slate-400 mt-1.5 leading-relaxed">{pilih(lang, c.desc, c.descEn)}</p>
              </button>
            );
          })}
        </div>

        <p className="text-center text-xs text-slate-400 mt-8">
          {t("Pilihan kamu akan diingat untuk kunjungan berikutnya — bisa diganti kapan saja lewat tombol departemen di header.")}
        </p>
      </div>
    </div>
  );
}

// ============================================================
// HALAMAN OPERATOR — hanya form ambil barang
// Dibuka lewat link khusus (…/#/ambil/<departemen>) supaya operator tidak
// melihat anggaran, pembelian, atau data lain. Pengambilannya ditulis ke
// dokumen terpisah `{dep}::stock-issues` agar tidak bentrok dengan aplikasi utama.
// ============================================================
function OperatorIssuePage({ dep }) {
  const { t } = useBahasa();
  const depInfo = DEPARTMENTS.find((d) => d.id === dep);
  const [loading, setLoading] = useState(true);
  const [levels, setLevels] = useState([]);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState("");
  const [toast, setToast] = useState("");
  const [recent, setRecent] = useState([]);
  const today = new Date().toISOString().slice(0, 10);
  const emptyForm = { key: "", qty: "", party: "", note: "" };
  const [form, setForm] = useState(emptyForm);

  const muat = useCallback(async () => {
    setError("");
    try {
      let years = [new Date().getFullYear()];
      try {
        const y = await window.storage.get(`${dep}::years`, false);
        if (y && y.value) {
          const parsed = JSON.parse(y.value);
          if (Array.isArray(parsed) && parsed.length) years = parsed;
        }
      } catch (e) {}

      const expensesByYear = {};
      for (const y of years) {
        try {
          const ex = await window.storage.get(`${dep}::expenses-${y}`, false);
          expensesByYear[y] = ex && ex.value ? JSON.parse(ex.value) : [];
        } catch (e) { expensesByYear[y] = []; }
      }

      let stockDoc = { items: [], movements: [], startDate: "" };
      try {
        const st = await window.storage.get(`${dep}::stock`, false);
        if (st && st.value) {
          const parsed = JSON.parse(st.value);
          if (parsed && typeof parsed === "object") stockDoc = parsed;
        }
      } catch (e) {}

      let issues = [];
      try {
        const oi = await window.storage.get(`${dep}::stock-issues`, false);
        if (oi && oi.value) {
          const parsed = JSON.parse(oi.value);
          if (Array.isArray(parsed)) issues = parsed;
        }
      } catch (e) {}

      const receipts = buildPurchaseReceipts(expensesByYear, stockDoc.startDate || "");
      setLevels(buildStockLevels(stockDoc, issues, receipts));
      setRecent([...issues].sort((a, b) => new Date(b.date) - new Date(a.date)).slice(0, 8));
    } catch (e) {
      setError("Tidak bisa memuat data stok. Periksa koneksi internet lalu muat ulang halaman.");
    } finally {
      setLoading(false);
    }
  }, [dep]);

  useEffect(() => { muat(); }, [muat]);

  const flash = (m) => { setToast(m); setTimeout(() => setToast(""), 2600); };

  const kirim = async () => {
    const row = levels.find((r) => r.key === form.key);
    const qty = num(form.qty);
    if (!row) { flash("Pilih barangnya dulu"); return; }
    if (qty <= 0) { flash("Jumlah harus lebih dari 0"); return; }
    if (!form.party.trim()) { flash("Isi nama pengambil dulu"); return; }
    if (qty > row.onHand) { flash(`Stok ${row.name} tinggal ${row.onHand} ${row.unit}`); return; }

    setSaving(true);
    try {
      // dibaca ulang tepat sebelum menulis, supaya entri operator lain tidak tertimpa
      let list = [];
      try {
        const cur = await window.storage.get(`${dep}::stock-issues`, false);
        if (cur && cur.value) {
          const parsed = JSON.parse(cur.value);
          if (Array.isArray(parsed)) list = parsed;
        }
      } catch (e) {}
      const entri = {
        id: uid(), date: today, name: row.name, unit: row.unit, qty,
        party: form.party.trim(), note: (form.note || "").trim(),
        at: new Date().toISOString(),
      };
      await window.storage.set(`${dep}::stock-issues`, JSON.stringify([...list, entri]), false);
      setForm({ ...emptyForm, party: form.party });
      flash(`Tercatat: ${qty} ${row.unit} ${row.name}`);
      await muat();
    } catch (e) {
      flash("Gagal menyimpan. Coba lagi.");
    } finally {
      setSaving(false);
    }
  };

  const terpilih = levels.find((r) => r.key === form.key);

  return (
    <div className="min-h-screen bg-slate-100 font-sans text-slate-800">
      <header className="bg-slate-900 text-slate-50 shadow-lg">
        <div className="max-w-2xl mx-auto px-4 sm:px-6 py-4 flex items-center gap-3">
          <img src={BRAND.logo} alt="" className="w-9 h-9 rounded-lg bg-white p-1 shrink-0" />
          <div>
            <h1 className="font-bold text-lg leading-tight">{t("Ambil Barang")}</h1>
            <p className="text-xs text-slate-400">{depInfo ? depInfo.label : dep}</p>
          </div>
        </div>
      </header>

      <main className="max-w-2xl mx-auto px-4 sm:px-6 py-6 space-y-4">
        {loading ? (
          <div className="flex items-center justify-center gap-3 text-slate-500 py-20">
            <Loader2 className="w-5 h-5 animate-spin" /> <span className="font-medium">{t("Memuat daftar barang...")}</span>
          </div>
        ) : error ? (
          <div className="bg-white border border-amber-200 rounded-2xl p-5 text-center">
            <AlertTriangle className="w-7 h-7 text-amber-500 mx-auto mb-2" />
            <p className="text-sm text-slate-600">{error}</p>
            <button onClick={() => window.location.reload()}
              className="mt-4 bg-slate-900 text-white text-sm font-semibold px-4 py-2 rounded-lg">{t("Coba Lagi")}</button>
          </div>
        ) : (
          <>
            <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-sm space-y-3">
              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1.5">{t("Barang yang diambil")}</label>
                <select value={form.key} onChange={(e) => setForm({ ...form, key: e.target.value, qty: "" })}
                  className="w-full border border-slate-200 rounded-lg px-3 py-2.5 text-sm bg-white focus:outline-none focus:ring-2 focus:ring-teal-500">
                  <option value="">{t("— Pilih barang —")}</option>
                  {levels.map((r) => (
                    <option key={r.key} value={r.key} disabled={r.onHand <= 0}>
                      {r.name} ({r.onHand <= 0 ? "stok habis" : `sisa ${r.onHand} ${r.unit}`})
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1.5">
                  Jumlah diambil {terpilih ? `(dalam ${terpilih.unit})` : ""}
                </label>
                <input type="number" min="1" max={terpilih ? terpilih.onHand : undefined}
                  value={form.qty} onChange={(e) => setForm({ ...form, qty: e.target.value })}
                  placeholder="0"
                  className="w-full border border-slate-200 rounded-lg px-3 py-2.5 text-sm text-right focus:outline-none focus:ring-2 focus:ring-teal-500" />
                {terpilih && (
                  <p className="text-xs text-slate-400 mt-1">
                    Sisa saat ini {terpilih.onHand} {terpilih.unit}
                    {terpilih.perPack > 1 && <> · 1 {terpilih.packUnit} = {terpilih.perPack} {terpilih.unit}</>}
                  </p>
                )}
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1.5">{t("Nama pengambil")}</label>
                <input value={form.party} onChange={(e) => setForm({ ...form, party: e.target.value })}
                  placeholder={t("Nama Anda")}
                  className="w-full border border-slate-200 rounded-lg px-3 py-2.5 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1.5">{t("Keperluan (opsional)")}</label>
                <input value={form.note} onChange={(e) => setForm({ ...form, note: e.target.value })}
                  placeholder={t("Mis. pemakaian ruang kemas")}
                  className="w-full border border-slate-200 rounded-lg px-3 py-2.5 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
              </div>

              <button onClick={kirim} disabled={saving}
                className="w-full flex items-center justify-center gap-2 bg-teal-600 hover:bg-teal-500 disabled:bg-slate-300 text-white text-sm font-bold px-4 py-3 rounded-xl">
                {saving ? <Loader2 className="w-4 h-4 animate-spin" /> : <Plus className="w-4 h-4" />}
                {saving ? "Menyimpan..." : "Catat Pengambilan"}
              </button>
              <p className="text-[11px] text-slate-400 text-center">
                Tanggal tercatat otomatis: {new Date(today + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" })}
              </p>
            </div>

            {recent.length > 0 && (
              <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
                <div className="px-4 py-3 bg-slate-50 border-b border-slate-100">
                  <h2 className="font-bold text-slate-800 text-sm">{t("Pengambilan Terakhir")}</h2>
                </div>
                <ul className="divide-y divide-slate-100">
                  {recent.map((r) => (
                    <li key={r.id} className="px-4 py-2.5 flex items-center justify-between gap-3">
                      <span className="min-w-0">
                        <span className="block font-semibold text-slate-800 text-sm truncate">{r.name}</span>
                        <span className="block text-xs text-slate-400">
                          {new Date(r.date + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short" })} · {r.party}
                        </span>
                      </span>
                      <span className="font-bold text-slate-700 text-sm shrink-0">−{num(r.qty)} {r.unit}</span>
                    </li>
                  ))}
                </ul>
              </div>
            )}

            <p className="text-xs text-slate-400 text-center px-4">
              {t("Halaman ini khusus untuk mencatat pengambilan barang. Kalau ada barang yang salah catat, hubungi admin — pembetulan dilakukan dari aplikasi utama.")}

            </p>
          </>
        )}
      </main>

      {toast && (
        <div className="fixed bottom-5 left-1/2 -translate-x-1/2 bg-slate-900 text-white text-sm font-medium px-4 py-2.5 rounded-lg shadow-lg max-w-[90vw] text-center">
          {toast}
        </div>
      )}
    </div>
  );
}

// Link operator: .../#/ambil/<departemen>
function bacaRuteOperator() {
  if (typeof window === "undefined") return null;
  const m = (window.location.hash || "").match(/^#\/ambil\/([a-z0-9_-]+)/i);
  if (!m) return null;
  const dep = m[1].toLowerCase();
  return DEPARTMENTS.some((d) => d.id === dep && d.id !== "quality") ? dep : null;
}

export default function BudgetTracker() {
  const { t, lang } = useBahasa();
  const [ruteOperator, setRuteOperator] = useState(bacaRuteOperator);
  useEffect(() => {
    const onHash = () => setRuteOperator(bacaRuteOperator());
    window.addEventListener("hashchange", onHash);
    return () => window.removeEventListener("hashchange", onHash);
  }, []);

  const [department, setDepartmentRaw] = useState(null);
  const [deptCheckDone, setDeptCheckDone] = useState(false);
  const [ready, setReady] = useState(false);
  const [years, setYears] = useState([]);
  const [currentYear, setCurrentYear] = useState(null);
  const [budgetsByYear, setBudgetsByYear] = useState({});
  const [expensesByYear, setExpensesByYear] = useState({});
  const [netSalesByYear, setNetSalesByYear] = useState({});
  const [requestsByYear, setRequestsByYear] = useState({});
  // Perjalanan dinas: anggaran 1 angka untuk setahun + daftar pengeluarannya.
  // Sengaja disimpan TERPISAH dari expenses (pembelian barang) supaya tidak ikut
  // terhitung di anggaran barang maupun di Forecast.
  const [travelByYear, setTravelByYear] = useState({});
  // Stok barang. Sengaja TIDAK dipecah per tahun: barang di gudang tidak hilang
  // waktu ganti tahun, jadi sisa stok Desember otomatis jadi stok awal Januari.
  //   items     : master barang (nama, satuan, stok minimum)
  //   movements : mutasi { type: "in" | "out" } — stok = jumlah masuk − jumlah keluar
  //   startDate : tanggal mulai stok dipantau. Pembelian SEBELUM tanggal ini tidak
  //               ikut muncul di daftar "menunggu diterima", karena barangnya sudah
  //               terlanjur masuk/terpakai sebelum fitur stok ada.
  const [stock, setStock] = useState({ items: [], movements: [], startDate: "" });
  // Pengambilan yang dikirim lewat link operator disimpan di DOKUMEN TERPISAH
  // (`{dep}::stock-issues`). Kalau digabung ke dokumen stok, operator dan aplikasi
  // utama bisa saling menimpa saat menulis bersamaan.
  const [operatorIssues, setOperatorIssues] = useState([]);
  const [settings, setSettings] = useState(DEFAULT_SETTINGS);
  const [tab, setTab] = useState("dashboard");
  const [saving, setSaving] = useState(false);
  const [showAddYear, setShowAddYear] = useState(false);
  const [newYearInput, setNewYearInput] = useState("");
  const [toast, setToast] = useState("");
  const [pdfLoading, setPdfLoading] = useState(false);
  const [showDeptMenu, setShowDeptMenu] = useState(false);

  const flashToast = useCallback((msg) => {
    setToast(msg);
    setTimeout(() => setToast(""), 2200);
  }, []);

  // Ganti departemen + ingat pilihan ini untuk kunjungan berikutnya (personal per orang/device)
  const setDepartment = useCallback((id) => {
    setDepartmentRaw(id);
    try { window.storage.set("lastDepartment", id, false); } catch (e) {}
  }, []);

  const goToLandingScreen = useCallback(async () => {
    try { await window.storage.delete("lastDepartment", false); } catch (e) {}
    setDepartmentRaw(null);
  }, []);

  // ---------- CEK DEPARTEMEN TERAKHIR (sekali saat aplikasi dibuka) ----------
  useEffect(() => {
    (async () => {
      try {
        const res = await window.storage.get("lastDepartment", false);
        const val = res && res.value ? res.value : null;
        if (val && DEPARTMENTS.some((d) => d.id === val)) {
          setDepartmentRaw(val);
        }
      } catch (e) {}
      setDeptCheckDone(true);
    })();
  }, []);

  // ---------- INITIAL LOAD (per-departemen, dengan migrasi data lama) ----------
  useEffect(() => {
    if (!department) {
      // Belum ada departemen dipilih (menunggu landing page / cek departemen terakhir)
      return;
    }
    if (department === "quality") {
      // Departemen ini tidak punya data sendiri — dia membaca data Pharma & Kosmetik
      // lewat efek terpisah (lihat QualityDashboard). Cukup tandai siap tanpa memuat apa pun.
      setReady(true);
      return;
    }
    setReady(false);
    (async () => {
      try {
        const dep = department;
        let yrs = [];
        let usingNewKey = false;
        try {
          const res = await window.storage.get(`${dep}::years`, false);
          if (res && res.value) { yrs = JSON.parse(res.value); usingNewKey = true; }
        } catch (e) {}

        // Migrasi satu kali: data lama (sebelum fitur departemen) dianggap milik "Pharma Non Pharma"
        let migrating = false;
        if (dep === "pharma" && !usingNewKey) {
          try {
            const legacy = await window.storage.get("years", false);
            if (legacy && legacy.value) {
              yrs = JSON.parse(legacy.value);
              migrating = true;
            }
          } catch (e) {}
        }

        let sett = DEFAULT_SETTINGS;
        try {
          const res = await window.storage.get(`${dep}::settings`, false);
          if (res && res.value) {
            const parsed = JSON.parse(res.value);
            sett = { ...DEFAULT_SETTINGS, ...parsed, signers: { ...DEFAULT_SETTINGS.signers, ...(parsed.signers || {}) } };
          } else if (migrating) {
            const legacySett = await window.storage.get("settings", false);
            if (legacySett && legacySett.value) {
              const parsed = JSON.parse(legacySett.value);
              sett = { ...DEFAULT_SETTINGS, ...parsed, signers: { ...DEFAULT_SETTINGS.signers, ...(parsed.signers || {}) } };
            }
          }
        } catch (e) {}

        if (!yrs.length) {
          yrs = [new Date().getFullYear()];
        }

        const budgets = {};
        const expenses = {};
        const netSales = {};
        const requests = {};
        const travel = {};
        for (const y of yrs) {
          try {
            const b = await window.storage.get(`${dep}::budget-${y}`, false);
            budgets[y] = b && b.value ? JSON.parse(b.value) : null;
          } catch (e) { budgets[y] = null; }
          if (budgets[y] === null && migrating) {
            try {
              const lb = await window.storage.get(`budget-${y}`, false);
              budgets[y] = lb && lb.value ? JSON.parse(lb.value) : null;
            } catch (e) {}
          }
          if (!budgets[y]) budgets[y] = { categories: [] };

          try {
            const ex = await window.storage.get(`${dep}::expenses-${y}`, false);
            expenses[y] = ex && ex.value ? JSON.parse(ex.value) : null;
          } catch (e) { expenses[y] = null; }
          if (expenses[y] === null && migrating) {
            try {
              const le = await window.storage.get(`expenses-${y}`, false);
              expenses[y] = le && le.value ? JSON.parse(le.value) : null;
            } catch (e) {}
          }
          if (!expenses[y]) expenses[y] = [];

          try {
            const ns = await window.storage.get(`${dep}::netsales-${y}`, false);
            netSales[y] = ns && ns.value ? JSON.parse(ns.value) : null;
          } catch (e) { netSales[y] = null; }
          if (netSales[y] === null && migrating) {
            try {
              const lns = await window.storage.get(`netsales-${y}`, false);
              netSales[y] = lns && lns.value ? JSON.parse(lns.value) : null;
            } catch (e) {}
          }
          if (!netSales[y]) netSales[y] = emptyMonths();

          try {
            const rq = await window.storage.get(`${dep}::requests-${y}`, false);
            requests[y] = rq && rq.value ? JSON.parse(rq.value) : null;
          } catch (e) { requests[y] = null; }
          if (requests[y] === null && migrating) {
            try {
              const lrq = await window.storage.get(`requests-${y}`, false);
              requests[y] = lrq && lrq.value ? JSON.parse(lrq.value) : null;
            } catch (e) {}
          }
          if (!requests[y]) requests[y] = [];

          // Perjalanan dinas (fitur baru) — tahun lama yang belum punya data ini
          // otomatis dimulai dari kosong, tidak mengganggu data yang sudah ada.
          try {
            const tv = await window.storage.get(`${dep}::travel-${y}`, false);
            travel[y] = tv && tv.value ? JSON.parse(tv.value) : null;
          } catch (e) { travel[y] = null; }
          if (!travel[y] || typeof travel[y] !== "object") travel[y] = { budget: 0, expenses: [] };
          if (typeof travel[y].budget !== "number") travel[y].budget = num(travel[y].budget);
          if (!Array.isArray(travel[y].expenses)) travel[y].expenses = [];
        }

        // Stok: satu dokumen per departemen, berlaku lintas tahun
        let stk = { items: [], movements: [], startDate: "" };
        try {
          const st = await window.storage.get(`${dep}::stock`, false);
          if (st && st.value) {
            const parsed = JSON.parse(st.value);
            if (parsed && typeof parsed === "object") {
              stk = {
                items: Array.isArray(parsed.items) ? parsed.items : [],
                movements: Array.isArray(parsed.movements) ? parsed.movements : [],
                startDate: typeof parsed.startDate === "string" ? parsed.startDate : "",
              };
            }
          }
        } catch (e) {}
        setStock(stk);

        let opIssues = [];
        try {
          const oi = await window.storage.get(`${dep}::stock-issues`, false);
          if (oi && oi.value) {
            const parsed = JSON.parse(oi.value);
            if (Array.isArray(parsed)) opIssues = parsed;
          }
        } catch (e) {}
        setOperatorIssues(opIssues);

        setYears(yrs.sort((a, b) => a - b));
        setBudgetsByYear(budgets);
        setExpensesByYear(expenses);
        setNetSalesByYear(netSales);
        setRequestsByYear(requests);
        setTravelByYear(travel);
        setSettings(sett);
        // Default ke tahun BERJALAN (bukan tahun paling lama dalam daftar) — kalau tahun
        // berjalan belum ada di daftar (misal baru tahun depan), pakai tahun terbaru yang ada.
        const runningYear = new Date().getFullYear();
        setCurrentYear(yrs.includes(runningYear) ? runningYear : Math.max(...yrs));
        setTab("dashboard");

        // Tuliskan hasil migrasi ke key baru (dan key "years"/"settings" baru walau bukan migrasi, untuk tahun pertama kali)
        try {
          await window.storage.set(`${dep}::years`, JSON.stringify(yrs), false);
          await window.storage.set(`${dep}::settings`, JSON.stringify(sett), false);
          for (const y of yrs) {
            await window.storage.set(`${dep}::budget-${y}`, JSON.stringify(budgets[y]), false);
            await window.storage.set(`${dep}::expenses-${y}`, JSON.stringify(expenses[y]), false);
            await window.storage.set(`${dep}::netsales-${y}`, JSON.stringify(netSales[y]), false);
            await window.storage.set(`${dep}::requests-${y}`, JSON.stringify(requests[y]), false);
            await window.storage.set(`${dep}::travel-${y}`, JSON.stringify(travel[y]), false);
          }
        } catch (e) {}

        if (migrating) {
          flashToast("Data lama berhasil dipindahkan ke departemen Pharma Non Pharma");
        }
      } finally {
        setReady(true);
      }
    })();
  }, [department]);

  // ---------- PERSIST HELPERS ----------
  const persistBudget = useCallback(async (year, data) => {
    setSaving(true);
    try {
      await window.storage.set(`${department}::budget-${year}`, JSON.stringify(data), false);
    } catch (e) {
      flashToast("Gagal menyimpan anggaran");
    } finally {
      setSaving(false);
    }
  }, [department, flashToast]);

  const persistExpenses = useCallback(async (year, data) => {
    setSaving(true);
    try {
      await window.storage.set(`${department}::expenses-${year}`, JSON.stringify(data), false);
    } catch (e) {
      flashToast("Gagal menyimpan data pembelian");
    } finally {
      setSaving(false);
    }
  }, [department, flashToast]);

  const persistSettings = useCallback(async (s) => {
    try {
      await window.storage.set(`${department}::settings`, JSON.stringify(s), false);
    } catch (e) {}
  }, [department]);

  const persistNetSales = useCallback(async (year, data) => {
    setSaving(true);
    try {
      await window.storage.set(`${department}::netsales-${year}`, JSON.stringify(data), false);
    } catch (e) {
      flashToast("Gagal menyimpan net sales");
    } finally {
      setSaving(false);
    }
  }, [department, flashToast]);

  const persistRequests = useCallback(async (year, data) => {
    setSaving(true);
    try {
      await window.storage.set(`${department}::requests-${year}`, JSON.stringify(data), false);
    } catch (e) {
      flashToast("Gagal menyimpan data request");
    } finally {
      setSaving(false);
    }
  }, [department, flashToast]);

  const persistTravel = useCallback(async (year, data) => {
    setSaving(true);
    try {
      await window.storage.set(`${department}::travel-${year}`, JSON.stringify(data), false);
    } catch (e) {
      flashToast("Gagal menyimpan data perjalanan dinas");
    } finally {
      setSaving(false);
    }
  }, [department, flashToast]);

  // ---------- YEAR MANAGEMENT ----------
  const addYear = useCallback(async (yearStr) => {
    const y = parseInt(yearStr, 10);
    if (!y || y < 2000 || y > 2100) {
      flashToast("Tahun tidak valid");
      return;
    }
    if (years.includes(y)) {
      setCurrentYear(y);
      setShowAddYear(false);
      setNewYearInput("");
      return;
    }
    const newYears = [...years, y].sort((a, b) => a - b);
    setYears(newYears);
    setBudgetsByYear((prev) => ({ ...prev, [y]: { categories: [] } }));
    setExpensesByYear((prev) => ({ ...prev, [y]: [] }));
    setNetSalesByYear((prev) => ({ ...prev, [y]: emptyMonths() }));
    setRequestsByYear((prev) => ({ ...prev, [y]: [] }));
    setTravelByYear((prev) => ({ ...prev, [y]: { budget: 0, expenses: [] } }));
    await window.storage.set(`${department}::years`, JSON.stringify(newYears), false);
    await persistBudget(y, { categories: [] });
    await persistExpenses(y, []);
    await persistNetSales(y, emptyMonths());
    await persistRequests(y, []);
    await persistTravel(y, { budget: 0, expenses: [] });
    setCurrentYear(y);
    setShowAddYear(false);
    setNewYearInput("");
    flashToast(`Tahun ${y} ditambahkan`);
  }, [years, department, persistBudget, persistExpenses, persistNetSales, persistRequests, persistTravel, flashToast]);

  // ---------- BUDGET (Anggaran) ----------
  const currentBudget = budgetsByYear[currentYear] || { categories: [] };
  const currentExpenses = expensesByYear[currentYear] || [];
  const currentNetSales = netSalesByYear[currentYear] || emptyMonths();
  const currentRequests = requestsByYear[currentYear] || [];
  const currentTravel = travelByYear[currentYear] || { budget: 0, expenses: [] };

  const setNetSalesMonth = useCallback((monthIdx, value) => {
    setNetSalesByYear((prev) => {
      const arr = [...(prev[currentYear] || emptyMonths())];
      arr[monthIdx] = num(value);
      return { ...prev, [currentYear]: arr };
    });
  }, [currentYear]);

  const updateBudget = useCallback((mutator) => {
    setBudgetsByYear((prev) => {
      const draft = JSON.parse(JSON.stringify(prev[currentYear] || { categories: [] }));
      mutator(draft);
      return { ...prev, [currentYear]: draft };
    });
  }, [currentYear]);

  const addCategory = useCallback(() => {
    updateBudget((draft) => {
      draft.categories.push({ id: uid(), akun: "", name: "", months: emptyMonths() });
    });
  }, [updateBudget]);

  const removeCategory = useCallback((id) => {
    updateBudget((draft) => {
      draft.categories = draft.categories.filter((c) => c.id !== id);
    });
  }, [updateBudget]);

  const setCategoryField = useCallback((id, field, value) => {
    updateBudget((draft) => {
      const cat = draft.categories.find((c) => c.id === id);
      if (cat) cat[field] = value;
    });
  }, [updateBudget]);

  const setCategoryMonth = useCallback((id, monthIdx, value) => {
    updateBudget((draft) => {
      const cat = draft.categories.find((c) => c.id === id);
      if (cat) cat.months[monthIdx] = num(value);
    });
  }, [updateBudget]);

  // ---------- EXPENSES (Pembelian) ----------
  const blankForm = { date: "", name: "", vendor: "", unit: "", price: "", qty: "", prNo: "", poNo: "", receiptNo: "", receiptDate: "" };
  const [form, setForm] = useState(blankForm);

  const addExpense = useCallback(() => {
    if (!form.date || !form.name || !form.qty || !form.price) {
      flashToast("Lengkapi tanggal, nama, harga, dan jumlah dulu");
      return;
    }
    const entry = {
      id: uid(),
      date: form.date,
      name: form.name,
      vendor: form.vendor || "",
      unit: form.unit || "-",
      price: num(form.price),
      qty: num(form.qty),
      total: num(form.price) * num(form.qty),
      prNo: form.prNo || "",
      poNo: form.poNo || "",
      receiptNo: form.receiptNo || "",
      receiptDate: form.receiptDate || "",
    };
    setExpensesByYear((prev) => {
      const list = [...(prev[currentYear] || []), entry];
      return { ...prev, [currentYear]: list };
    });
    setForm(blankForm);
    flashToast("Barang ditambahkan");
  }, [form, currentYear, flashToast]);

  const removeExpense = useCallback((id) => {
    setExpensesByYear((prev) => {
      const list = (prev[currentYear] || []).filter((e) => e.id !== id);
      return { ...prev, [currentYear]: list };
    });
  }, [currentYear]);

  const updateExpenseField = useCallback((id, field, value) => {
    setExpensesByYear((prev) => {
      const list = (prev[currentYear] || []).map((e) => {
        if (e.id !== id) return e;
        const updated = { ...e, [field]: (field === "price" || field === "qty") ? num(value) : value };
        updated.total = num(updated.price) * num(updated.qty);
        return updated;
      });
      return { ...prev, [currentYear]: list };
    });
  }, [currentYear]);

  // Full replace, used by the "Edit Barang" modal to save all fields at once
  const replaceExpense = useCallback((id, draft) => {
    setExpensesByYear((prev) => {
      const list = (prev[currentYear] || []).map((e) => {
        if (e.id !== id) return e;
        const updated = {
          ...e,
          date: draft.date,
          name: draft.name,
          vendor: draft.vendor || "",
          unit: draft.unit || "-",
          price: num(draft.price),
          qty: num(draft.qty),
          prNo: draft.prNo || "",
          poNo: draft.poNo || "",
          receiptNo: draft.receiptNo || "",
          receiptDate: draft.receiptDate || "",
        };
        updated.total = num(updated.price) * num(updated.qty);
        return updated;
      });
      return { ...prev, [currentYear]: list };
    });
    flashToast("Perubahan barang disimpan");
  }, [currentYear, flashToast]);

  const persistStock = useCallback(async (data) => {
    setSaving(true);
    try {
      await window.storage.set(`${department}::stock`, JSON.stringify(data), false);
    } catch (e) {
      flashToast("Gagal menyimpan data stok");
    } finally {
      setSaving(false);
    }
  }, [department, flashToast]);

  // ---------- DEBOUNCED AUTO-SAVE ----------
  // Saves ~600ms after the last change instead of on every keystroke, so rapid typing
  // (e.g. typing a Rupiah amount digit by digit) can't race and overwrite itself with
  // a half-typed value in storage.
  const currentBudgetData = budgetsByYear[currentYear];
  const currentExpensesData = expensesByYear[currentYear];
  const currentNetSalesData = netSalesByYear[currentYear];

  useEffect(() => {
    if (!ready || !currentYear || !currentBudgetData) return;
    const t = setTimeout(() => { persistBudget(currentYear, currentBudgetData); }, 600);
    return () => clearTimeout(t);
  }, [currentBudgetData, currentYear, ready, persistBudget]);

  useEffect(() => {
    if (!ready || !currentYear || !currentExpensesData) return;
    const t = setTimeout(() => { persistExpenses(currentYear, currentExpensesData); }, 600);
    return () => clearTimeout(t);
  }, [currentExpensesData, currentYear, ready, persistExpenses]);

  useEffect(() => {
    if (!ready || !currentYear || !currentNetSalesData) return;
    const t = setTimeout(() => { persistNetSales(currentYear, currentNetSalesData); }, 600);
    return () => clearTimeout(t);
  }, [currentNetSalesData, currentYear, ready, persistNetSales]);

  const currentRequestsData = requestsByYear[currentYear];
  useEffect(() => {
    if (!ready || !currentYear || !currentRequestsData) return;
    const t = setTimeout(() => { persistRequests(currentYear, currentRequestsData); }, 600);
    return () => clearTimeout(t);
  }, [currentRequestsData, currentYear, ready, persistRequests]);

  const currentTravelData = travelByYear[currentYear];
  useEffect(() => {
    if (!ready || !currentYear || !currentTravelData) return;
    const t = setTimeout(() => { persistTravel(currentYear, currentTravelData); }, 600);
    return () => clearTimeout(t);
  }, [currentTravelData, currentYear, ready, persistTravel]);

  useEffect(() => {
    if (!ready || !stock) return;
    const t = setTimeout(() => { persistStock(stock); }, 600);
    return () => clearTimeout(t);
  }, [stock, ready, persistStock]);

  // ---------- PERJALANAN DINAS ----------
  // Anggaran dinas berdiri sendiri (1 angka untuk setahun), dan pengeluarannya
  // mengurangi sisa anggaran dinas — TIDAK menyentuh anggaran pembelian barang.
  const setTravelBudget = useCallback((value) => {
    setTravelByYear((prev) => {
      const cur = prev[currentYear] || { budget: 0, expenses: [] };
      return { ...prev, [currentYear]: { ...cur, budget: num(value) } };
    });
  }, [currentYear]);

  const addTravelExpense = useCallback((draft) => {
    const person = (draft.person || "").trim();
    const destination = (draft.destination || "").trim();
    const amount = num(draft.amount);
    if (!person || !destination || amount <= 0) {
      flashToast("Lengkapi nama, tujuan, dan biaya perjalanan dinas");
      return false;
    }
    const entry = {
      id: uid(),
      date: draft.date || new Date().toISOString().slice(0, 10),
      person,
      destination,
      purpose: (draft.purpose || "").trim(),
      amount,
    };
    setTravelByYear((prev) => {
      const cur = prev[currentYear] || { budget: 0, expenses: [] };
      return { ...prev, [currentYear]: { ...cur, expenses: [...cur.expenses, entry] } };
    });
    flashToast("Pengeluaran perjalanan dinas dicatat");
    return true;
  }, [currentYear, flashToast]);

  const updateTravelExpense = useCallback((id, draft) => {
    setTravelByYear((prev) => {
      const cur = prev[currentYear] || { budget: 0, expenses: [] };
      const list = cur.expenses.map((t) => (t.id === id ? {
        ...t,
        date: draft.date || t.date,
        person: (draft.person || "").trim() || t.person,
        destination: (draft.destination || "").trim() || t.destination,
        purpose: (draft.purpose || "").trim(),
        amount: num(draft.amount),
      } : t));
      return { ...prev, [currentYear]: { ...cur, expenses: list } };
    });
    flashToast("Perubahan perjalanan dinas disimpan");
  }, [currentYear, flashToast]);

  const removeTravelExpense = useCallback((id) => {
    setTravelByYear((prev) => {
      const cur = prev[currentYear] || { budget: 0, expenses: [] };
      return { ...prev, [currentYear]: { ...cur, expenses: cur.expenses.filter((t) => t.id !== id) } };
    });
  }, [currentYear]);

  // ---------- STOK BARANG ----------
  // Barang masuk ke stok otomatis dari No. Receipt di tab Pembelian. Yang disimpan
  // di sini hanya: master barang (satuan + stok minimum), stok awal hasil opname,
  // dan pengambilan barang.
  const ensureStockItem = useCallback((items, name, unit) => {
    const key = normKey(name);
    const found = items.find((it) => normKey(it.name) === key);
    if (found) return { items, item: found };
    const baru = { id: uid(), name: (name || "").trim(), unit: (unit || "").trim() || "pcs", minStock: 0 };
    return { items: [...items, baru], item: baru };
  }, []);

  // Dipakai untuk stok awal (opname) dan penyesuaian — BUKAN penerimaan dari pembelian
  const addOpnameStock = useCallback((draft) => {
    const qty = num(draft.qty);
    const name = (draft.name || "").trim();
    if (!name) { flashToast("Nama barang belum diisi"); return false; }
    if (qty <= 0) { flashToast(t("Jumlah harus lebih dari 0")); return false; }
    setStock((prev) => {
      const { items, item } = ensureStockItem(prev.items || [], name, draft.unit);
      const mv = {
        id: uid(), type: "in", itemId: item.id,
        date: draft.date || new Date().toISOString().slice(0, 10),
        qty, party: (draft.party || "").trim(), note: (draft.note || "").trim(), expenseId: null,
      };
      return { ...prev, items, movements: [...(prev.movements || []), mv] };
    });
    return true;
  }, [ensureStockItem, flashToast]);

  const issueStock = useCallback((draft) => {
    const qty = num(draft.qty);
    const name = (draft.name || "").trim();
    if (!name) { flashToast("Barang belum dipilih"); return false; }
    if (qty <= 0) { flashToast("Jumlah ambil harus lebih dari 0"); return false; }
    if (!(draft.party || "").trim()) { flashToast("Nama pengambil belum diisi"); return false; }
    if (qty > num(draft.onHand)) {
      flashToast(`Stok ${name} cuma ${num(draft.onHand)} — tidak bisa ambil ${qty}`);
      return false;
    }
    setStock((prev) => {
      const { items, item } = ensureStockItem(prev.items || [], name, draft.unit);
      const mv = {
        id: uid(), type: "out", itemId: item.id,
        date: draft.date || new Date().toISOString().slice(0, 10),
        qty, party: (draft.party || "").trim(), note: (draft.note || "").trim(), expenseId: null,
      };
      return { ...prev, items, movements: [...(prev.movements || []), mv] };
    });
    return true;
  }, [ensureStockItem, flashToast]);

  // Stok minimum disetel per nama barang. Kalau barangnya baru muncul dari penerimaan
  // otomatis dan belum punya baris master, barisnya dibuat saat angka minimum diisi.
  // Isi per kemasan: beli 1 box = 10 pcs. Stok, pengambilan, dan alert memakai
  // satuan pakai (pcs); penerimaan dari pembelian dikalikan angka ini.
  const setStockPack = useCallback((name, unit, patch) => {
    setStock((prev) => {
      const { items, item } = ensureStockItem(prev.items || [], name, unit);
      return {
        ...prev,
        items: items.map((it) => (it.id === item.id ? {
          ...it,
          ...(patch.perPack !== undefined ? { perPack: Math.max(1, num(patch.perPack) || 1) } : {}),
          ...(patch.unit !== undefined ? { unit: (patch.unit || "").trim() || it.unit } : {}),
        } : it)),
      };
    });
  }, [ensureStockItem]);

  const setStockMinimum = useCallback((name, unit, value) => {
    setStock((prev) => {
      const { items, item } = ensureStockItem(prev.items || [], name, unit);
      return { ...prev, items: items.map((it) => (it.id === item.id ? { ...it, minStock: num(value) } : it)) };
    });
  }, [ensureStockItem]);

  // Hanya menghapus baris master + mutasi manualnya. Penerimaan dari pembelian tidak
  // bisa dihapus dari sini — itu dihapus dengan mengosongkan No. Receipt di tab Pembelian.
  const removeStockItem = useCallback((name) => {
    setStock((prev) => {
      const key = normKey(name);
      const target = (prev.items || []).find((it) => normKey(it.name) === key);
      if (!target) return prev;
      return {
        ...prev,
        items: (prev.items || []).filter((it) => it.id !== target.id),
        movements: (prev.movements || []).filter((m) => m.itemId !== target.id),
      };
    });
  }, []);

  const setStockStartDate = useCallback((date) => {
    setStock((prev) => ({ ...prev, startDate: date || "" }));
  }, []);

  // Menghapus pengambilan yang masuk lewat link operator. Dibaca ulang dulu supaya
  // entri baru dari operator yang belum sempat termuat tidak ikut terhapus.
  const removeOperatorIssue = useCallback(async (id) => {
    setSaving(true);
    try {
      let list = [];
      try {
        const cur = await window.storage.get(`${department}::stock-issues`, false);
        if (cur && cur.value) {
          const parsed = JSON.parse(cur.value);
          if (Array.isArray(parsed)) list = parsed;
        }
      } catch (e) {}
      const next = list.filter((o) => o.id !== id);
      await window.storage.set(`${department}::stock-issues`, JSON.stringify(next), false);
      setOperatorIssues(next);
    } catch (e) {
      flashToast("Gagal menghapus data pengambilan");
    } finally {
      setSaving(false);
    }
  }, [department, flashToast]);

  const removeStockMovement = useCallback((id) => {
    setStock((prev) => ({ ...prev, movements: (prev.movements || []).filter((m) => m.id !== id) }));
  }, []);

  // ---------- REQUEST PEMBELIAN (SPV) ----------
  const addRequest = useCallback((productName, qty, requestedBy) => {
    if (!productName || !productName.trim() || !qty || num(qty) <= 0) {
      flashToast("Lengkapi nama produk dan jumlah dulu");
      return false;
    }
    const entry = {
      id: uid(),
      productName: productName.trim(),
      qty: num(qty),
      requestedBy: (requestedBy || "").trim(),
      requestDate: new Date().toISOString().slice(0, 10),
      status: "pending", // pending | approved | rejected
      rejectReason: "",
      decidedAt: "",
    };
    setRequestsByYear((prev) => {
      const list = [...(prev[currentYear] || []), entry];
      return { ...prev, [currentYear]: list };
    });
    flashToast("Request pembelian terkirim ke tim Pembelian");
    return true;
  }, [currentYear, flashToast]);

  const approveRequest = useCallback((id) => {
    let approvedReq = null;
    setRequestsByYear((prev) => {
      const list = (prev[currentYear] || []).map((r) => {
        if (r.id !== id) return r;
        approvedReq = r;
        return { ...r, status: "approved", decidedAt: new Date().toISOString().slice(0, 10) };
      });
      return { ...prev, [currentYear]: list };
    });
    flashToast("Request disetujui — lengkapi data pembelian di form di bawah");
    return approvedReq;
  }, [currentYear, flashToast]);

  const rejectRequest = useCallback((id, reason) => {
    setRequestsByYear((prev) => {
      const list = (prev[currentYear] || []).map((r) => (
        r.id === id ? { ...r, status: "rejected", rejectReason: reason || "", decidedAt: new Date().toISOString().slice(0, 10) } : r
      ));
      return { ...prev, [currentYear]: list };
    });
    flashToast("Request ditolak");
  }, [currentYear, flashToast]);

  const deleteRequest = useCallback((id) => {
    setRequestsByYear((prev) => {
      const list = (prev[currentYear] || []).filter((r) => r.id !== id);
      return { ...prev, [currentYear]: list };
    });
  }, [currentYear]);

  // ---------- COMPUTED MONTHLY DATA ----------
  // monthlyData = angka GABUNGAN (pembelian barang + perjalanan dinas).
  // Dipakai untuk semua metrik Dashboard, Excel, dan PDF, sesuai keputusan:
  // dinas ikut penuh ke Total Anggaran, Total Realisasi, % Terpakai, Penghematan,
  // dan Rasio Realisasi terhadap Net Sales. Anggaran dinas yang berupa 1 angka setahun dibagi
  // rata 12 bulan supaya bisa dibandingkan per bulan. Forecast TETAP tidak
  // memakai angka dinas (lihat computeItemForecast — sumbernya expensesByYear saja).
  const monthlyData = useMemo(() => {
    const budgetTotals = emptyMonths();
    currentBudget.categories.forEach((c) => {
      c.months.forEach((v, i) => { budgetTotals[i] += num(v); });
    });
    const travelMonthlyBudget = num(currentTravel.budget) / 12;
    if (travelMonthlyBudget > 0) {
      for (let i = 0; i < 12; i++) budgetTotals[i] += travelMonthlyBudget;
    }
    const actualTotals = emptyMonths();
    currentExpenses.forEach((e) => {
      const d = new Date(e.date + "T00:00:00");
      if (!isNaN(d)) {
        const m = d.getMonth();
        actualTotals[m] += num(e.total);
      }
    });
    (currentTravel.expenses || []).forEach((t) => {
      const d = new Date(t.date + "T00:00:00");
      if (!isNaN(d)) actualTotals[d.getMonth()] += num(t.amount);
    });
    return MONTHS.map((label, i) => {
      const budget = budgetTotals[i];
      const actual = actualTotals[i];
      const netSales = num(currentNetSales[i]);
      const pct = budget > 0 ? (actual / budget) * 100 : (actual > 0 ? 100 : 0);
      let status = "green";
      if (budget > 0) {
        if (pct >= settings.redPct) status = "red";
        else if (pct >= settings.yellowPct) status = "yellow";
      } else if (actual > 0) {
        status = "red";
      }
      const savingPct = budget > 0 ? ((budget - actual) / budget) * 100 : (actual > 0 ? -100 : 0);
      const ratio = netSales > 0 ? (actual / netSales) * 100 : 0;
      return { label, month: MONTHS_FULL[i], monthIdx: i, budget, actual, netSales, ratio, pct, status, savingPct };
    });
  }, [currentBudget, currentExpenses, currentNetSales, currentTravel, settings]);

  const yearBudgetTotal = monthlyData.reduce((s, m) => s + m.budget, 0);
  const yearActualTotal = monthlyData.reduce((s, m) => s + m.actual, 0);
  const yearNetSalesTotal = monthlyData.reduce((s, m) => s + m.netSales, 0);

  // Angka khusus BARANG saja (tanpa dinas) — dipakai di tab Pembelian dan sheet
  // "Pembelian" di Excel, karena di sana yang didaftar memang hanya barang.
  const goodsBudgetTotal = currentBudget.categories.reduce(
    (s, c) => s + c.months.reduce((a, v) => a + num(v), 0), 0
  );
  const goodsActualTotal = currentExpenses.reduce((s, e) => s + num(e.total), 0);

  // YTD (year-to-date): hanya bulan yang sudah lewat yang dihitung, supaya Anggaran/Net Sales
  // bulan depan yang sudah diisi di awal tahun tidak ikut menarik naik/turun rasio.
  // Definisi ini DIPAKAI SAMA PERSIS di sini, di Export Excel/PDF, dan di dashboard
  // Quality & Operational — supaya angkanya tidak lagi beda-beda di tiap tempat.
  const nowYTD = new Date();
  const cutoffMonthNum = currentYear < nowYTD.getFullYear() ? 12 : (currentYear > nowYTD.getFullYear() ? 0 : nowYTD.getMonth() + 1);
  const effectiveCutoff = cutoffMonthNum > 0 ? cutoffMonthNum : 12;
  const elapsedMonths = monthlyData.filter((m) => (m.monthIdx + 1) <= effectiveCutoff);
  const budgetYTD = elapsedMonths.reduce((s, m) => s + m.budget, 0);
  const actualYTD = elapsedMonths.reduce((s, m) => s + m.actual, 0);
  const netSalesYTD = elapsedMonths.reduce((s, m) => s + m.netSales, 0);

  // % Terpakai & Ratio: rata-rata dari persentase TIAP BULAN (AVERAGEIF, sama seperti D16/F16
  // di Excel) — supaya angkanya sama persis dengan laporan Excel. Penghematan tetap pakai
  // total-dibagi-total (cara finance yang benar untuk baris H16), tidak diubah.
  const pctPerMonthApp = elapsedMonths.map((m) => (m.budget > 0 ? (m.actual / m.budget) * 100 : 0));
  const ratioPerMonthApp = elapsedMonths.map((m) => (m.netSales > 0 ? (m.actual / m.netSales) * 100 : 0));
  const yearPctTerpakaiYTD = pctPerMonthApp.length ? pctPerMonthApp.reduce((s, v) => s + v, 0) / pctPerMonthApp.length : 0;
  const yearSavingPct = budgetYTD > 0 ? ((budgetYTD - actualYTD) / budgetYTD) * 100 : 0;
  const yearRatio = ratioPerMonthApp.length ? ratioPerMonthApp.reduce((s, v) => s + v, 0) / ratioPerMonthApp.length : 0;

  const receivedCount = currentExpenses.filter((e) => e.receiptNo && e.receiptNo.trim() !== "").length;
  const pendingCount = currentExpenses.length - receivedCount;
  const pendingRequestCount = currentRequests.filter((r) => r.status === "pending").length;

  // ---------- PERJALANAN DINAS (pos anggaran terpisah) ----------
  const travelBudgetTotal = num(currentTravel.budget);
  const travelUsedTotal = currentTravel.expenses.reduce((s, t) => s + num(t.amount), 0);
  const travelRemaining = travelBudgetTotal - travelUsedTotal;
  const travelPctUsed = travelBudgetTotal > 0 ? (travelUsedTotal / travelBudgetTotal) * 100 : 0;
  const travelTripCount = currentTravel.expenses.length;

  // ---------- STOK (angka turunan) ----------
  // Barang MASUK otomatis dari pembelian yang No. Receipt-nya sudah diisi di tab
  // Pembelian. Yang dicatat manual di tab Stok hanya stok awal/opname dan
  // pengambilan. Pengambilan lewat halaman operator disimpan di dokumen terpisah.
  const stockStartDate = stock.startDate || "";

  const purchaseReceipts = useMemo(
    () => buildPurchaseReceipts(expensesByYear, stockStartDate),
    [expensesByYear, stockStartDate]
  );

  const stockLevels = useMemo(
    () => buildStockLevels(stock, operatorIssues, purchaseReceipts),
    [stock, operatorIssues, purchaseReceipts]
  );

  // Pembelian yang No. Receipt-nya masih kosong = barang belum dianggap masuk stok
  const awaitingReceiptRows = useMemo(() => {
    const out = [];
    Object.keys(expensesByYear).forEach((y) => {
      (expensesByYear[y] || []).forEach((e) => {
        if ((e.receiptNo || "").trim()) return;
        if (stockStartDate && e.date < stockStartDate) return;
        out.push({ id: e.id, year: Number(y), date: e.date, name: e.name, unit: e.unit || "pcs", qty: num(e.qty), vendor: e.vendor || "" });
      });
    });
    return out.sort((a, b) => new Date(b.date) - new Date(a.date));
  }, [expensesByYear, stockStartDate]);

  const preStartPendingCount = useMemo(() => {
    if (!stockStartDate) return 0;
    let n = 0;
    Object.keys(expensesByYear).forEach((y) => {
      (expensesByYear[y] || []).forEach((e) => { if (e.date < stockStartDate) n += 1; });
    });
    return n;
  }, [expensesByYear, stockStartDate]);

  const stockItemsById = useMemo(() => {
    const m = {};
    (stock.items || []).forEach((it) => { m[it.id] = it; });
    return m;
  }, [stock.items]);

  const stockAlerts = stockLevels.filter((r) => r.status !== "aman");
  const stockNeedOrderCount = stockAlerts.length;
  const stockItemCount = stockLevels.length;

  // Riwayat gabungan: penerimaan otomatis + opname + pengambilan (aplikasi & operator)
  const stockHistory = useMemo(() => {
    const unitOf = (name) => {
      const lv = stockLevels.find((r) => r.key === normKey(name));
      return lv ? lv.unit : "";
    };
    const auto = purchaseReceipts.map((p) => {
      const lv = stockLevels.find((r) => r.key === normKey(p.name));
      const perPack = lv ? lv.perPack : 1;
      const konversi = perPack > 1 ? ` (${p.qty} ${p.packUnit} × ${perPack})` : "";
      return {
        id: `rcpt-${p.id}`, kind: "receipt", type: "in", date: p.date, name: p.name,
        unit: lv ? lv.unit : p.packUnit, qty: p.qty * perPack, party: p.vendor,
        note: `No. Receipt ${p.receiptNo}${konversi}`,
      };
    });
    const manual = (stock.movements || []).map((m) => {
      const it = stockItemsById[m.itemId];
      return {
        id: m.id, kind: m.type === "in" ? "opname" : "issue", type: m.type, date: m.date,
        name: it ? it.name : "(barang dihapus)", unit: it ? it.unit : "",
        qty: num(m.qty), party: m.party, note: m.note,
      };
    });
    const fromOperator = (operatorIssues || []).map((o) => ({
      id: o.id, kind: "operator", type: "out", date: o.date, name: o.name,
      unit: o.unit || unitOf(o.name), qty: num(o.qty), party: o.party,
      note: o.note ? `${o.note} · via link operator` : "via link operator",
    }));
    return [...auto, ...manual, ...fromOperator].sort((a, b) => new Date(b.date) - new Date(a.date));
  }, [purchaseReceipts, stock.movements, stockItemsById, operatorIssues, stockLevels]);

  const statusStyles = {
    green: { bar: "bg-emerald-500", text: "text-emerald-700", chip: "bg-emerald-50 text-emerald-700 border-emerald-200", label: "Aman", ring: "ring-emerald-200", icon: CheckCircle2, iconColor: "text-emerald-500" },
    yellow: { bar: "bg-amber-500", text: "text-amber-700", chip: "bg-amber-50 text-amber-700 border-amber-200", label: "Mendekati", ring: "ring-amber-200", icon: AlertTriangle, iconColor: "text-amber-500" },
    red: { bar: "bg-red-500", text: "text-red-700", chip: "bg-red-50 text-red-700 border-red-200", label: "Melebihi", ring: "ring-red-200", icon: XCircle, iconColor: "text-red-500" },
  };

  // ---------- EXPORT TO EXCEL (analyst-style) ----------
  const exportExcel = useCallback(() => {
    const wb = XLSX.utils.book_new();
    const today = new Date().toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" });
    const thin = { style: "thin", color: { rgb: "D1D5DB" } };
    const borderAll = { top: thin, bottom: thin, left: thin, right: thin };
    const headerFill = { patternType: "solid", fgColor: { rgb: "0F172A" } };
    const headerFont = { bold: true, color: { rgb: "FFFFFF" } };
    const titleFont = { bold: true, sz: 14, color: { rgb: "0F172A" } };
    const subFont = { italic: true, sz: 9, color: { rgb: "64748B" } };
    const moneyFmt = '"Rp" #,##0';
    const pctFmt = "0.0";

    const styleHeaderRow = (ws, rowIdx, colCount) => {
      for (let c = 0; c < colCount; c++) {
        const ref = XLSX.utils.encode_cell({ r: rowIdx, c });
        if (!ws[ref]) continue;
        ws[ref].s = { font: headerFont, fill: headerFill, alignment: { horizontal: "center", vertical: "center" }, border: borderAll };
      }
    };
    const styleDataCell = (ws, r, c, opts = {}) => {
      const ref = XLSX.utils.encode_cell({ r, c });
      if (!ws[ref]) return;
      ws[ref].s = { border: borderAll, alignment: { horizontal: opts.align || "left", vertical: "center" }, ...(opts.money ? { numFmt: moneyFmt } : {}) };
      if (opts.money) ws[ref].z = moneyFmt;
    };

    // ===== Sheet 1: Ringkasan Eksekutif =====
    const depLabel = (DEPARTMENTS.find((d) => d.id === department) || {}).label || department;
    const ringkasanAOA = [
      [`LAPORAN ANGGARAN & REALISASI PEMBELIAN — ${currentYear}`],
      [`Departemen ${depLabel} · Dibuat otomatis pada ${today}`],
      [],
      ["INDIKATOR", "NILAI"],
      ["Total Anggaran (Barang + Perjalanan Dinas)", yearBudgetTotal],
      ["Total Realisasi (Barang + Perjalanan Dinas)", yearActualTotal],
      ["Sisa Anggaran", yearBudgetTotal - yearActualTotal],
      ["Persentase Terpakai", yearBudgetTotal > 0 ? Number(((yearActualTotal / yearBudgetTotal) * 100).toFixed(1)) : 0],
      ["Persentase Penghematan", Number(yearSavingPct.toFixed(1))],
      ["Jumlah Transaksi Pembelian", currentExpenses.length],
      ["Barang Sudah Diterima (ada No. Receipt)", receivedCount],
      ["Barang Menunggu Penerimaan", pendingCount],
      [],
      ["STATUS BULANAN", "", "", "", ""],
      ["Bulan", "Anggaran", "Realisasi", "% Terpakai", "Status"],
      ...monthlyData.map((m) => [m.month, m.budget, m.actual, Number(m.pct.toFixed(1)), statusStyles[m.status].label]),
    ];
    const wsRingkasan = XLSX.utils.aoa_to_sheet(ringkasanAOA);
    wsRingkasan["!cols"] = [{ wch: 34 }, { wch: 16 }, { wch: 16 }, { wch: 14 }, { wch: 14 }];
    wsRingkasan["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 4 } },
      { s: { r: 13, c: 0 }, e: { r: 13, c: 4 } },
    ];
    if (wsRingkasan["A1"]) wsRingkasan["A1"].s = { font: titleFont };
    if (wsRingkasan["A2"]) wsRingkasan["A2"].s = { font: subFont };
    if (wsRingkasan["A14"]) wsRingkasan["A14"].s = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "0D9488" } } };
    styleHeaderRow(wsRingkasan, 3, 2);
    styleHeaderRow(wsRingkasan, 14, 5);
    for (let r = 4; r <= 11; r++) {
      styleDataCell(wsRingkasan, r, 0);
      styleDataCell(wsRingkasan, r, 1, { align: "right", money: [4,5,6].includes(r) });
    }
    monthlyData.forEach((m, i) => {
      const r = 15 + i;
      styleDataCell(wsRingkasan, r, 0);
      styleDataCell(wsRingkasan, r, 1, { align: "right", money: true });
      styleDataCell(wsRingkasan, r, 2, { align: "right", money: true });
      styleDataCell(wsRingkasan, r, 3, { align: "right" });
      styleDataCell(wsRingkasan, r, 4, { align: "center" });
      const statusRef = XLSX.utils.encode_cell({ r, c: 4 });
      const colorMap = { Aman: "059669", Mendekati: "B45309", Melebihi: "DC2626" };
      const val = ringkasanAOA[r][4];
      if (wsRingkasan[statusRef]) {
        wsRingkasan[statusRef].s = { ...wsRingkasan[statusRef].s, font: { bold: true, color: { rgb: colorMap[val] || "0F172A" } } };
      }
    });
    XLSX.utils.book_append_sheet(wb, wsRingkasan, "Ringkasan");

    // ===== Sheet 2: Anggaran =====
    const budgetHeader = ["Akun", "Mata Anggaran", ...MONTHS, "Total"];
    const budgetRows = currentBudget.categories.map((c) => {
      const total = c.months.reduce((s, v) => s + num(v), 0);
      return [c.akun, c.name, ...c.months, total];
    });
    // Baris perjalanan dinas: 1 angka setahun, ditampilkan dibagi rata 12 bulan
    // supaya TOTAL di bawah sama persis dengan Total Anggaran di Dashboard.
    if (travelBudgetTotal > 0) {
      const perMonth = travelBudgetTotal / 12;
      budgetRows.push(["—", "Perjalanan Dinas (anggaran tahunan ÷ 12)", ...MONTHS.map(() => perMonth), travelBudgetTotal]);
    }
    const totalRow = ["", "TOTAL", ...monthlyData.map((m) => m.budget), yearBudgetTotal];
    const wsBudget = XLSX.utils.aoa_to_sheet([
      [`USULAN ANGGARAN CALENDARIZED ${currentYear}`],
      [],
      budgetHeader,
      ...budgetRows,
      totalRow,
    ]);
    wsBudget["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: budgetHeader.length - 1 } }];
    if (wsBudget["A1"]) wsBudget["A1"].s = { font: titleFont };
    wsBudget["!cols"] = [{ wch: 12 }, { wch: 26 }, ...MONTHS.map(() => ({ wch: 12 })), { wch: 15 }];
    styleHeaderRow(wsBudget, 2, budgetHeader.length);
    for (let r = 3; r < 3 + budgetRows.length; r++) {
      styleDataCell(wsBudget, r, 0, { align: "center" });
      styleDataCell(wsBudget, r, 1);
      for (let c = 2; c < budgetHeader.length; c++) styleDataCell(wsBudget, r, c, { align: "right", money: true });
    }
    const totalRowIdx = 3 + budgetRows.length;
    for (let c = 0; c < budgetHeader.length; c++) {
      const ref = XLSX.utils.encode_cell({ r: totalRowIdx, c });
      if (wsBudget[ref]) wsBudget[ref].s = { font: { bold: true }, fill: { patternType: "solid", fgColor: { rgb: "F1F5F9" } }, border: borderAll, numFmt: c >= 2 ? moneyFmt : undefined, alignment: { horizontal: c >= 2 ? "right" : "left" } };
    }
    XLSX.utils.book_append_sheet(wb, wsBudget, "Anggaran");

    // ===== Sheet 3: Pembelian (dikelompokkan per bulan) =====
    const expenseHeader = ["Tanggal", "Nama Barang", "Vendor", "Satuan", "Harga Satuan", "Jumlah", "Total Harga", "No. PR", "No. PO", "No. Receipt", "Tgl Diterima", "Status"];
    const COL = { tanggal: 0, nama: 1, vendor: 2, satuan: 3, harga: 4, jumlah: 5, total: 6, pr: 7, po: 8, receipt: 9, receiptDate: 10, status: 11 };
    const aoa3 = [[`DETAIL PEMBELIAN BARANG ${currentYear}`], [], expenseHeader];
    const monthHeadingRows = [];
    const subtotalRows = [];
    const dataRowMeta = []; // {row, received}

    for (let mi = 0; mi < 12; mi++) {
      const items = currentExpenses
        .filter((e) => { const d = new Date(e.date + "T00:00:00"); return !isNaN(d) && d.getMonth() === mi; })
        .sort((a, b) => new Date(a.date) - new Date(b.date));
      if (items.length === 0) continue;
      monthHeadingRows.push(aoa3.length);
      const monthTotal = items.reduce((s, e) => s + num(e.total), 0);
      aoa3.push([`${MONTHS_FULL[mi]} ${currentYear}`, "", "", "", "", "", "", "", "", "", "", ""]);
      items.forEach((e) => {
        dataRowMeta.push({ row: aoa3.length, received: !!(e.receiptNo && e.receiptNo.trim() !== "") });
        aoa3.push([e.date, e.name, e.vendor || "-", e.unit, e.price, e.qty, e.total, e.prNo || "-", e.poNo || "-", e.receiptNo || "-", e.receiptDate || "-", e.receiptNo ? "Diterima" : "Menunggu"]);
      });
      subtotalRows.push(aoa3.length);
      aoa3.push(["", `Subtotal ${MONTHS[mi]}`, "", "", "", "", monthTotal, "", "", "", "", ""]);
    }
    aoa3.push(["", "TOTAL PEMBELIAN BARANG TAHUN", "", "", "", "", goodsActualTotal, "", "", "", "", ""]);
    const grandTotalRow = aoa3.length - 1;

    const wsExpenses = XLSX.utils.aoa_to_sheet(aoa3);
    wsExpenses["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: expenseHeader.length - 1 } },
      ...monthHeadingRows.map((r) => ({ s: { r, c: 0 }, e: { r, c: expenseHeader.length - 1 } })),
    ];
    if (wsExpenses["A1"]) wsExpenses["A1"].s = { font: titleFont };
    wsExpenses["!cols"] = [{ wch: 12 }, { wch: 28 }, { wch: 18 }, { wch: 10 }, { wch: 14 }, { wch: 9 }, { wch: 15 }, { wch: 12 }, { wch: 12 }, { wch: 14 }, { wch: 14 }, { wch: 12 }];
    styleHeaderRow(wsExpenses, 2, expenseHeader.length);

    monthHeadingRows.forEach((r) => {
      const ref = XLSX.utils.encode_cell({ r, c: 0 });
      if (wsExpenses[ref]) wsExpenses[ref].s = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "0D9488" } }, alignment: { horizontal: "left", vertical: "center" } };
    });
    dataRowMeta.forEach(({ row: r, received }) => {
      styleDataCell(wsExpenses, r, COL.tanggal, { align: "center" });
      styleDataCell(wsExpenses, r, COL.nama);
      styleDataCell(wsExpenses, r, COL.vendor);
      styleDataCell(wsExpenses, r, COL.satuan, { align: "center" });
      styleDataCell(wsExpenses, r, COL.harga, { align: "right", money: true });
      styleDataCell(wsExpenses, r, COL.jumlah, { align: "center" });
      styleDataCell(wsExpenses, r, COL.total, { align: "right", money: true });
      styleDataCell(wsExpenses, r, COL.pr, { align: "center" });
      styleDataCell(wsExpenses, r, COL.po, { align: "center" });
      styleDataCell(wsExpenses, r, COL.receipt, { align: "center" });
      styleDataCell(wsExpenses, r, COL.receiptDate, { align: "center" });
      styleDataCell(wsExpenses, r, COL.status, { align: "center" });
      const statusRef = XLSX.utils.encode_cell({ r, c: COL.status });
      if (wsExpenses[statusRef]) wsExpenses[statusRef].s = { ...wsExpenses[statusRef].s, font: { bold: true, color: { rgb: received ? "059669" : "B45309" } } };
    });
    subtotalRows.forEach((r) => {
      for (let c = 0; c < expenseHeader.length; c++) {
        const ref = XLSX.utils.encode_cell({ r, c });
        if (wsExpenses[ref]) wsExpenses[ref].s = { font: { bold: true, italic: true }, fill: { patternType: "solid", fgColor: { rgb: "ECFDF5" } }, border: borderAll, numFmt: c === COL.total ? moneyFmt : undefined, alignment: { horizontal: c === COL.total ? "right" : "left" } };
      }
    });
    for (let c = 0; c < expenseHeader.length; c++) {
      const ref = XLSX.utils.encode_cell({ r: grandTotalRow, c });
      if (wsExpenses[ref]) wsExpenses[ref].s = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "0F172A" } }, border: borderAll, numFmt: c === COL.total ? moneyFmt : undefined, alignment: { horizontal: c === COL.total ? "right" : "left" } };
    }
    XLSX.utils.book_append_sheet(wb, wsExpenses, "Pembelian");

    // ===== Sheet 4: Analisis Bulanan (pakai rumus asli, Net Sales & Ratio) =====
    const dashHeader = ["Bulan", "Anggaran", "Realisasi", "% Terpakai", "Net Sales", "Rasio Realisasi/Net Sales", "Status", "% Penghematan"];
    const dashRows = monthlyData.map((m) => [m.month, m.budget, m.actual, 0, m.netSales, 0, "", 0]);
    const aoa4 = [
      [`ANALISIS ANGGARAN VS REALISASI ${currentYear}`],
      [`Dibuat otomatis pada ${today} — semua kolom bertanda * berisi rumus, sumber angka lihat bagian Keterangan di bawah`],
      dashHeader,
      ...dashRows,
      ["TOTAL", yearBudgetTotal, yearActualTotal, 0, yearNetSalesTotal, 0, "", 0],
    ];
    const wsDash = XLSX.utils.aoa_to_sheet(aoa4);
    wsDash["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: dashHeader.length - 1 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: dashHeader.length - 1 } },
    ];
    if (wsDash["A1"]) wsDash["A1"].s = { font: titleFont };
    if (wsDash["A2"]) wsDash["A2"].s = { font: subFont };
    wsDash["!cols"] = [{ wch: 14 }, { wch: 16 }, { wch: 16 }, { wch: 12 }, { wch: 16 }, { wch: 20 }, { wch: 14 }, { wch: 16 }, { wch: 2 }, { wch: 20 }, { wch: 10 }, { wch: 8, hidden: true }];
    styleHeaderRow(wsDash, 2, dashHeader.length);

    // Ambang batas alert ditaruh sebagai sel nyata (K1/K2) supaya formula Status bisa merujuk ke sana
    wsDash["J1"] = { t: "s", v: "Ambang Kuning (%)", s: { font: { bold: true, color: { rgb: "B45309" } } } };
    wsDash["K1"] = { t: "n", v: settings.yellowPct / 100, z: "0.0%", s: { font: { bold: true, color: { rgb: "B45309" } }, border: borderAll } };
    wsDash["J2"] = { t: "s", v: "Ambang Merah (%)", s: { font: { bold: true, color: { rgb: "DC2626" } } } };
    wsDash["K2"] = { t: "n", v: settings.redPct / 100, z: "0.0%", s: { font: { bold: true, color: { rgb: "DC2626" } }, border: borderAll } };

    // Bulan berjalan (s/d bulan ini) — dipakai supaya bulan yang belum terjadi TIDAK ikut menarik turun rata-rata TOTAL
    const nowForCutoff = new Date();
    const cutoffMonthNum = currentYear < nowForCutoff.getFullYear() ? 12 : (currentYear > nowForCutoff.getFullYear() ? 0 : nowForCutoff.getMonth() + 1);
    const effectiveCutoff = cutoffMonthNum > 0 ? cutoffMonthNum : 12; // tahun depan yang belum mulai: fallback rata-ratakan semua drpd error
    wsDash["J3"] = { t: "s", v: "Bulan Berjalan (s/d)", s: { font: { bold: true, color: { rgb: "0F172A" } } } };
    wsDash["K3"] = { t: "n", v: effectiveCutoff, z: "0", s: { font: { bold: true, color: { rgb: "0F172A" } }, border: borderAll } };

    const colorMap = { Aman: "059669", Mendekati: "B45309", Melebihi: "DC2626" };
    dashRows.forEach((row, i) => {
      const r = 3 + i;
      const xr = r + 1; // nomor baris Excel (1-based)
      styleDataCell(wsDash, r, 0, { align: "center" });
      styleDataCell(wsDash, r, 1, { align: "right" }); wsDash[XLSX.utils.encode_cell({ r, c: 1 })].z = moneyFmt;
      styleDataCell(wsDash, r, 2, { align: "right" }); wsDash[XLSX.utils.encode_cell({ r, c: 2 })].z = moneyFmt;
      styleDataCell(wsDash, r, 4, { align: "right" }); wsDash[XLSX.utils.encode_cell({ r, c: 4 })].z = moneyFmt;

      // Kolom L (tersembunyi): nomor urut bulan 1-12, dipakai AVERAGEIF baris TOTAL
      wsDash[XLSX.utils.encode_cell({ r, c: 11 })] = { t: "n", v: i + 1, s: { border: borderAll, alignment: { horizontal: "center" } } };

      wsDash[XLSX.utils.encode_cell({ r, c: 3 })] = {
        t: "n", f: `IF(B${xr}=0,0,C${xr}/B${xr})`, v: monthlyData[i].budget > 0 ? monthlyData[i].actual / monthlyData[i].budget : 0, z: "0.0%",
        s: { border: borderAll, alignment: { horizontal: "right" } },
      };
      wsDash[XLSX.utils.encode_cell({ r, c: 5 })] = {
        t: "n", f: `IF(E${xr}=0,0,C${xr}/E${xr})`, v: monthlyData[i].netSales > 0 ? monthlyData[i].actual / monthlyData[i].netSales : 0, z: "0.00%",
        s: { border: borderAll, alignment: { horizontal: "right" } },
      };
      const statusLabel = statusStyles[monthlyData[i].status].label;
      wsDash[XLSX.utils.encode_cell({ r, c: 6 })] = {
        t: "str", f: `IF(D${xr}>=$K$2,"Melebihi",IF(D${xr}>=$K$1,"Mendekati","Aman"))`, v: statusLabel,
        s: { border: borderAll, alignment: { horizontal: "center" }, font: { bold: true, color: { rgb: colorMap[statusLabel] || "0F172A" } } },
      };
      wsDash[XLSX.utils.encode_cell({ r, c: 7 })] = {
        t: "n", f: `IF(B${xr}=0,0,ROUND((B${xr}-C${xr})/B${xr}*100,1))`, v: Number(monthlyData[i].savingPct.toFixed(1)), z: pctFmt,
        s: { border: borderAll, alignment: { horizontal: "right" } },
      };
    });

    // Baris TOTAL — juga pakai rumus SUM/IF, bukan angka mati
    const totalR = 3 + dashRows.length;
    const totalXr = totalR + 1;
    const firstXr = 4;
    const lastXr = 3 + dashRows.length;
    const fillTotal = { patternType: "solid", fgColor: { rgb: "F1F5F9" } };
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 0 })] = { t: "s", v: "TOTAL", s: { font: { bold: true }, border: borderAll, fill: fillTotal } };
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 1 })] = { t: "n", f: `SUM(B${firstXr}:B${lastXr})`, v: yearBudgetTotal, z: moneyFmt, s: { font: { bold: true }, border: borderAll, fill: fillTotal, alignment: { horizontal: "right" } } };
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 2 })] = { t: "n", f: `SUM(C${firstXr}:C${lastXr})`, v: yearActualTotal, z: moneyFmt, s: { font: { bold: true }, border: borderAll, fill: fillTotal, alignment: { horizontal: "right" } } };
    const monthsElapsedExcel = monthlyData.filter((m) => (m.monthIdx + 1) <= effectiveCutoff);
    const avgDVal = monthsElapsedExcel.length ? monthsElapsedExcel.reduce((s, m) => s + (m.budget > 0 ? m.actual / m.budget : 0), 0) / monthsElapsedExcel.length : 0;
    const avgFVal = monthsElapsedExcel.length ? monthsElapsedExcel.reduce((s, m) => s + (m.netSales > 0 ? m.actual / m.netSales : 0), 0) / monthsElapsedExcel.length : 0;
    const sumifB = `SUMIF($L$${firstXr}:$L$${lastXr},"<="&$K$3,B${firstXr}:B${lastXr})`;
    const sumifC = `SUMIF($L$${firstXr}:$L$${lastXr},"<="&$K$3,C${firstXr}:C${lastXr})`;
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 3 })] = { t: "n", f: `AVERAGEIF($L$${firstXr}:$L$${lastXr},"<="&$K$3,D${firstXr}:D${lastXr})`, v: avgDVal, z: "0.0%", s: { font: { bold: true }, border: borderAll, fill: fillTotal, alignment: { horizontal: "right" } } };
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 4 })] = { t: "n", f: `SUM(E${firstXr}:E${lastXr})`, v: yearNetSalesTotal, z: moneyFmt, s: { font: { bold: true }, border: borderAll, fill: fillTotal, alignment: { horizontal: "right" } } };
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 5 })] = { t: "n", f: `AVERAGEIF($L$${firstXr}:$L$${lastXr},"<="&$K$3,F${firstXr}:F${lastXr})`, v: avgFVal, z: "0.00%", s: { font: { bold: true }, border: borderAll, fill: fillTotal, alignment: { horizontal: "right" } } };
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 6 })] = { t: "str", f: `IF(D${totalXr}>=$K$2,"Melebihi",IF(D${totalXr}>=$K$1,"Mendekati","Aman"))`, v: "", s: { font: { bold: true }, border: borderAll, fill: fillTotal, alignment: { horizontal: "center" } } };
    // % Penghematan (H16) — dihitung dengan cara finance yang benar: Anggaran YTD dibandingkan
    // Realisasi YTD (apple-to-apple, bulan yang sama), BUKAN Anggaran 1 tahun penuh dibanding
    // Realisasi yang baru berjalan sebagian — supaya tidak melebih-lebihkan persentase hemat.
    wsDash[XLSX.utils.encode_cell({ r: totalR, c: 7 })] = { t: "n", f: `IF(${sumifB}=0,0,ROUND((${sumifB}-${sumifC})/${sumifB}*100,1))`, v: Number(yearSavingPct.toFixed(1)), z: pctFmt, s: { font: { bold: true }, border: borderAll, fill: fillTotal, alignment: { horizontal: "right" } } };

    // Bagian Keterangan & Rumus — supaya siapa pun paham asal & proses tiap angka
    let legendR = totalR + 2;
    wsDash[XLSX.utils.encode_cell({ r: legendR, c: 0 })] = { t: "s", v: "KETERANGAN & RUMUS YANG DIPAKAI", s: { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "0D9488" } } } };
    wsDash["!merges"].push({ s: { r: legendR, c: 0 }, e: { r: legendR, c: dashHeader.length - 1 } });
    const legendLines = [
      `• % Terpakai = Realisasi ÷ Anggaran, sel diformat Percentage (%). Contoh rumus di sel D4: =IF(B4=0,0,C4/B4)`,
      `• Rasio Realisasi/Net Sales = Realisasi ÷ Net Sales, sel diformat Percentage (%) dengan 2 desimal supaya angka kecil tetap terlihat. Contoh rumus di sel F4: =IF(E4=0,0,C4/E4)`,
      `• % Penghematan = (Anggaran − Realisasi) ÷ Anggaran × 100. Contoh rumus di sel H4: =IF(B4=0,0,ROUND((B4-C4)/B4*100,1))`,
      `• Status = "Aman" jika % Terpakai < ${settings.yellowPct}% (sel K1, disimpan sebagai ${(settings.yellowPct / 100).toFixed(2)}); "Mendekati" jika ≥ ${settings.yellowPct}%; "Melebihi" jika ≥ ${settings.redPct}% (sel K2)`,
      `• Baris TOTAL: Anggaran/Realisasi/Net Sales pakai SUM(...) satu tahun penuh. % Terpakai (D16) dan Rasio Realisasi/Net Sales (F16) pakai AVERAGEIF(...) — rata-rata dari persentase tiap bulan, HANYA bulan s/d "Bulan Berjalan" (sel K3 = ${effectiveCutoff}). % Penghematan (H16) dihitung dengan cara finance yang benar: SUMIF(...) Anggaran YTD dibandingkan Realisasi YTD (apple-to-apple, periode yang sama) — BUKAN Anggaran satu tahun penuh dibanding Realisasi yang baru berjalan sebagian, supaya persentase hemat tidak berlebihan`,
      `• Klik sel mana pun di kolom % Terpakai, Ratio, Status, atau % Penghematan untuk melihat rumus aslinya di formula bar Excel`,
    ];
    legendLines.forEach((line, i) => {
      const r = legendR + 1 + i;
      wsDash[XLSX.utils.encode_cell({ r, c: 0 })] = { t: "s", v: line, s: { font: { sz: 10, color: { rgb: "334155" } } } };
      wsDash["!merges"].push({ s: { r, c: 0 }, e: { r, c: dashHeader.length - 1 } });
    });

    // Blok tanda tangan (Dibuat / Diketahui / Disetujui)
    const signR = legendR + legendLines.length + 2;
    const signerCols = [1, 4, 6]; // kolom B, E, G — beri jarak antar blok tanda tangan
    const signerLabels = ["Dibuat Oleh :", "Diketahui Oleh :", "Disetujui Oleh :"];
    const signerNames = [settings.signers?.dibuat || "", settings.signers?.diketahui || "", settings.signers?.disetujui || ""];
    signerLabels.forEach((label, i) => {
      const c = signerCols[i];
      wsDash[XLSX.utils.encode_cell({ r: signR, c })] = { t: "s", v: label, s: { font: { bold: true } } };
      // baris kosong untuk tanda tangan tulis tangan
      wsDash[XLSX.utils.encode_cell({ r: signR + 4, c })] = { t: "s", v: signerNames[i], s: { font: { underline: true } } };
    });
    wsDash["!rows"] = wsDash["!rows"] || [];

    wsDash["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: signR + 5, c: 11 } });
    XLSX.utils.book_append_sheet(wb, wsDash, "Analisis Bulanan");

    // ===== Sheet 5: Perjalanan Dinas =====
    const travelHeader = ["Tanggal", "Nama Pegawai", "Tujuan", "Keperluan", "Biaya"];
    const travelSorted = [...(currentTravel.expenses || [])].sort((a, b) => new Date(a.date) - new Date(b.date));
    const travelRows = travelSorted.map((t) => [
      new Date(t.date + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" }),
      t.person, t.destination, t.purpose || "-", num(t.amount),
    ]);
    const travelAOA = [
      [`PERJALANAN DINAS ${currentYear}`],
      [`Departemen ${depLabel} · Dibuat otomatis pada ${today}`],
      [],
      ["Anggaran Dinas Setahun", travelBudgetTotal],
      ["Sudah Terpakai", travelUsedTotal],
      ["Sisa Anggaran", travelRemaining],
      ["Jumlah Perjalanan", travelSorted.length],
      [],
      travelHeader,
      ...travelRows,
      ["", "", "", "TOTAL", travelUsedTotal],
    ];
    const wsTravel = XLSX.utils.aoa_to_sheet(travelAOA);
    wsTravel["!cols"] = [{ wch: 16 }, { wch: 24 }, { wch: 20 }, { wch: 30 }, { wch: 16 }];
    wsTravel["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 4 } },
    ];
    if (wsTravel["A1"]) wsTravel["A1"].s = { font: titleFont };
    if (wsTravel["A2"]) wsTravel["A2"].s = { font: subFont };
    for (let r = 3; r <= 6; r++) {
      styleDataCell(wsTravel, r, 0);
      styleDataCell(wsTravel, r, 1, { align: "right", money: r <= 5 });
    }
    styleHeaderRow(wsTravel, 8, travelHeader.length);
    for (let r = 9; r < 9 + travelRows.length; r++) {
      for (let c = 0; c < travelHeader.length; c++) styleDataCell(wsTravel, r, c, { align: c === 4 ? "right" : "left", money: c === 4 });
    }
    const travelTotalR = 9 + travelRows.length;
    for (let c = 0; c < travelHeader.length; c++) {
      const ref = XLSX.utils.encode_cell({ r: travelTotalR, c });
      if (wsTravel[ref]) wsTravel[ref].s = { font: { bold: true }, fill: { patternType: "solid", fgColor: { rgb: "EEF2FF" } }, border: borderAll, numFmt: c === 4 ? moneyFmt : undefined, alignment: { horizontal: c === 4 ? "right" : "right" } };
    }
    const noteR = travelTotalR + 2;
    wsTravel[XLSX.utils.encode_cell({ r: noteR, c: 0 })] = { t: "s", v: "Catatan: biaya perjalanan dinas IKUT dihitung di Total Anggaran, Total Realisasi, % Terpakai, Penghematan, dan Rasio Realisasi terhadap Net Sales. Anggaran dinas (1 angka setahun) dibagi rata 12 bulan saat dibandingkan per bulan. Perjalanan dinas TIDAK ikut dihitung di Forecast rencana pembelian barang.", s: { font: { sz: 10, color: { rgb: "334155" } } } };
    wsTravel["!merges"].push({ s: { r: noteR, c: 0 }, e: { r: noteR, c: 4 } });
    wsTravel["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: noteR, c: 4 } });
    XLSX.utils.book_append_sheet(wb, wsTravel, "Perjalanan Dinas");

    // ===== Sheet 6: Stok =====
    const stokHeader = ["Nama Barang", "Satuan", "Masuk dari Receipt", "Stok Awal/Opname", "Keluar", "Sisa Stok", "Stok Minimum", "Status"];
    const stokRows = stockLevels.map((r) => [
      r.name, r.unit, r.fromReceipt, r.fromOpname, r.totalOut, r.onHand, r.minStock,
      r.status === "minus" ? "Minus - cek data" : r.status === "habis" ? "Habis" : r.status === "order" ? "Perlu Order" : "Aman",
    ]);
    const mutasiHeader = ["Tanggal", "Jenis", "Barang", "Jumlah", "Vendor / Nama", "Keterangan"];
    const mutasiRows = [...stockHistory]
      .sort((a, b) => new Date(a.date) - new Date(b.date))
      .map((h) => [
        new Date(h.date + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" }),
        h.kind === "receipt" ? "Terima (Receipt)" : h.kind === "opname" ? "Stok Awal" : "Diambil",
        h.name,
        (h.type === "in" ? 1 : -1) * num(h.qty),
        h.party || "-",
        h.note || "-",
      ]);
    const stokAOA = [
      ["MONITORING STOK BARANG"],
      [`Departemen ${depLabel} · Dibuat otomatis pada ${today}`],
      [stockStartDate
        ? `Stok dipantau sejak ${new Date(stockStartDate + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" })} · berlaku lintas tahun · barang masuk otomatis dari No. Receipt`
        : "Tanggal mulai pantau stok belum ditentukan · barang masuk otomatis dari No. Receipt"],
      [],
      stokHeader,
      ...stokRows,
      [],
      ["RIWAYAT KELUAR MASUK BARANG"],
      mutasiHeader,
      ...mutasiRows,
    ];
    const wsStok = XLSX.utils.aoa_to_sheet(stokAOA);
    wsStok["!cols"] = [{ wch: 34 }, { wch: 10 }, { wch: 18 }, { wch: 17 }, { wch: 10 }, { wch: 11 }, { wch: 14 }, { wch: 14 }];
    wsStok["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 7 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 7 } },
      { s: { r: 2, c: 0 }, e: { r: 2, c: 7 } },
    ];
    if (wsStok["A1"]) wsStok["A1"].s = { font: titleFont };
    if (wsStok["A2"]) wsStok["A2"].s = { font: subFont };
    if (wsStok["A3"]) wsStok["A3"].s = { font: subFont };
    styleHeaderRow(wsStok, 4, stokHeader.length);
    for (let r = 5; r < 5 + stokRows.length; r++) {
      for (let c = 0; c < stokHeader.length; c++) {
        styleDataCell(wsStok, r, c, { align: c === 0 ? "left" : c === 1 || c === 7 ? "center" : "right" });
      }
      const stRef = XLSX.utils.encode_cell({ r, c: 7 });
      const stVal = stokAOA[r][7];
      const stColor = { "Minus - cek data": "991B1B", Habis: "DC2626", "Perlu Order": "B45309", Aman: "059669" }[stVal] || "0F172A";
      if (wsStok[stRef]) wsStok[stRef].s = { ...wsStok[stRef].s, font: { bold: true, color: { rgb: stColor } } };
    }
    const mutasiTitleR = 5 + stokRows.length + 1;
    wsStok["!merges"].push({ s: { r: mutasiTitleR, c: 0 }, e: { r: mutasiTitleR, c: 5 } });
    const mtRef = XLSX.utils.encode_cell({ r: mutasiTitleR, c: 0 });
    if (wsStok[mtRef]) wsStok[mtRef].s = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "0D9488" } } };
    styleHeaderRow(wsStok, mutasiTitleR + 1, mutasiHeader.length);
    for (let r = mutasiTitleR + 2; r < mutasiTitleR + 2 + mutasiRows.length; r++) {
      for (let c = 0; c < mutasiHeader.length; c++) {
        styleDataCell(wsStok, r, c, { align: c === 3 ? "right" : c === 1 ? "center" : "left" });
      }
    }
    XLSX.utils.book_append_sheet(wb, wsStok, "Stok");

    const out = XLSX.write(wb, { type: "array", bookType: "xlsx", cellStyles: true });
    const blob = new Blob([out], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Laporan_Anggaran_${depLabel.replace(/\s+/g, "_")}_${currentYear}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    flashToast("Excel berhasil diunduh");
  }, [department, currentBudget, currentExpenses, currentTravel, monthlyData, currentYear, yearBudgetTotal, yearActualTotal, goodsActualTotal, yearNetSalesTotal, yearSavingPct, yearPctTerpakaiYTD, yearRatio, travelBudgetTotal, travelUsedTotal, travelRemaining, stockLevels, stockHistory, stockStartDate, settings, receivedCount, pendingCount, statusStyles, flashToast]);

  // ---------- EXPORT TO PDF ----------
  // Catatan penting: window.open() dan window.print() dari DALAM artifact ini diblokir oleh
  // sandbox, dan memuat library eksternal (mis. jsPDF dari CDN) secara dinamis memicu
  // pelanggaran CSP yang mem-block seluruh artifact. Jadi kita TIDAK melakukan itu lagi.
  // Sebagai gantinya: buat file HTML laporan yang berdiri sendiri lalu diunduh sebagai file
  // biasa (mekanisme Blob + <a download> — sama persis dengan cara Export Excel yang sudah
  // terbukti jalan). File itu dibuka OLEH USER di tab browser normal (di luar sandbox
  // artifact), jadi window.print() di dalam file itu berjalan normal tanpa halangan.
  const exportPDF = useCallback(() => {
    setPdfLoading(true);
    try {
      const today = new Date().toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" });
      const depLabel = (DEPARTMENTS.find((d) => d.id === department) || {}).label || department;
      const colorMap = { green: [5, 150, 105], yellow: [180, 83, 9], red: [220, 38, 38] };
      const ratioOf = (m) => (m.netSales > 0 ? (m.actual / m.netSales) * 100 : 0);

      const doc = new jsPDF({ unit: "mm", format: "a4" });
      const pageW = doc.internal.pageSize.getWidth();
      const marginX = 14;
      let y = 16;

      doc.setFont("helvetica", "bold");
      doc.setFontSize(15);
      doc.setTextColor(15, 23, 42);
      doc.text(`ANALISIS ANGGARAN VS REALISASI ${currentYear}`, marginX, y);
      y += 5;
      doc.setFont("helvetica", "normal");
      doc.setFontSize(9);
      doc.setTextColor(100, 116, 139);
      doc.text(`${BRAND.appName} — ${BRAND.appLongName}  |  Departemen ${depLabel}  |  Dicetak pada ${today}`, marginX, y);
      y += 8;

      // Kartu ringkasan
      const cards = [
        ["Total Anggaran", idr(yearBudgetTotal)],
        ["Total Realisasi", idr(yearActualTotal)],
        ["Total Net Sales", idr(yearNetSalesTotal)],
        ["Penghematan", `${yearSavingPct.toFixed(1)}%`],
      ];
      const cardW = (pageW - marginX * 2 - 9) / 4;
      cards.forEach((c, i) => {
        const x = marginX + i * (cardW + 3);
        doc.setDrawColor(226, 232, 240);
        doc.roundedRect(x, y, cardW, 16, 2, 2);
        doc.setFontSize(7);
        doc.setTextColor(148, 163, 184);
        doc.text(c[0].toUpperCase(), x + 3, y + 5.5);
        doc.setFontSize(10.5);
        doc.setTextColor(15, 23, 42);
        doc.setFont("helvetica", "bold");
        doc.text(c[1], x + 3, y + 12);
        doc.setFont("helvetica", "normal");
      });
      y += 23;

      // Grafik batang: Anggaran vs Realisasi per bulan
      doc.setFontSize(10.5);
      doc.setFont("helvetica", "bold");
      doc.setTextColor(15, 23, 42);
      doc.text("Tren Anggaran vs Realisasi per Bulan", marginX, y);
      y += 4;
      const chartH = 32;
      const chartW = pageW - marginX * 2;
      const maxVal = Math.max(1, ...monthlyData.map((m) => Math.max(m.budget, m.actual)));
      const groupW = chartW / 12;
      monthlyData.forEach((m, i) => {
        const barW = (groupW - 2) / 2;
        const gx = marginX + i * groupW;
        const hB = Math.max(0.5, (m.budget / maxVal) * chartH);
        const hA = Math.max(0.5, (m.actual / maxVal) * chartH);
        doc.setFillColor(203, 213, 225);
        doc.rect(gx, y + chartH - hB, barW, hB, "F");
        doc.setFillColor(13, 148, 136);
        doc.rect(gx + barW + 1, y + chartH - hA, barW, hA, "F");
        doc.setFontSize(6);
        doc.setTextColor(100, 116, 139);
        doc.text(m.label, gx + groupW / 2 - 3, y + chartH + 4);
      });
      y += chartH + 10;

      // Tabel rincian bulanan
      const body = monthlyData.map((m) => [
        m.month, idr(m.budget), idr(m.actual), `${m.pct.toFixed(1)}%`, idr(m.netSales),
        `${ratioOf(m).toFixed(2)}%`, statusStyles[m.status].label, `${m.savingPct.toFixed(1)}%`,
      ]);
      body.push([
        "TOTAL", idr(yearBudgetTotal), idr(yearActualTotal), `${yearPctTerpakaiYTD.toFixed(1)}%`,
        idr(yearNetSalesTotal), `${yearRatio.toFixed(2)}%`, "-", `${yearSavingPct.toFixed(1)}%`,
      ]);

      autoTable(doc, {
        startY: y,
        head: [["Bulan", "Anggaran", "Realisasi", "% Terpakai", "Net Sales", "Rasio Realisasi/Net Sales", "Status", "% Hemat"]],
        body,
        styles: { fontSize: 7, cellPadding: 1.6 },
        headStyles: { fillColor: [15, 23, 42], textColor: 255, fontSize: 7 },
        columnStyles: { 1: { halign: "right" }, 2: { halign: "right" }, 3: { halign: "right" }, 4: { halign: "right" }, 5: { halign: "right" }, 6: { halign: "center" }, 7: { halign: "right" } },
        didParseCell: (data) => {
          if (data.section === "body" && data.column.index === 6 && data.row.index < monthlyData.length) {
            data.cell.styles.textColor = colorMap[monthlyData[data.row.index].status] || [15, 23, 42];
            data.cell.styles.fontStyle = "bold";
          }
          if (data.row.index === monthlyData.length) {
            data.cell.styles.fillColor = [240, 253, 250];
            data.cell.styles.fontStyle = "bold";
          }
        },
        margin: { left: marginX, right: marginX },
      });

      // ----- Rincian Perjalanan Dinas -----
      const travelSortedPdf = [...(currentTravel.expenses || [])].sort((a, b) => new Date(a.date) - new Date(b.date));
      if (travelBudgetTotal > 0 || travelSortedPdf.length > 0) {
        let ty = doc.lastAutoTable.finalY + 10;
        if (ty > 230) { doc.addPage(); ty = 20; }
        doc.setFontSize(10.5);
        doc.setFont("helvetica", "bold");
        doc.setTextColor(15, 23, 42);
        doc.text(`Rincian Perjalanan Dinas ${currentYear}`, marginX, ty);
        ty += 4;
        doc.setFont("helvetica", "normal");
        doc.setFontSize(7.5);
        doc.setTextColor(100, 116, 139);
        doc.text(
          `Anggaran ${idr(travelBudgetTotal)}  |  Terpakai ${idr(travelUsedTotal)}  |  ${travelRemaining < 0 ? "Melebihi" : "Sisa"} ${idr(Math.abs(travelRemaining))}  |  ${travelSortedPdf.length} perjalanan`,
          marginX, ty
        );
        ty += 3;
        autoTable(doc, {
          startY: ty,
          head: [["Tanggal", "Nama Pegawai", "Tujuan", "Keperluan", "Biaya"]],
          body: travelSortedPdf.length
            ? [
                ...travelSortedPdf.map((t) => [
                  new Date(t.date + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" }),
                  t.person, t.destination, t.purpose || "-", idr(t.amount),
                ]),
                ["", "", "", "TOTAL", idr(travelUsedTotal)],
              ]
            : [["-", "Belum ada perjalanan dinas dicatat", "", "", "-"]],
          styles: { fontSize: 7, cellPadding: 1.6 },
          headStyles: { fillColor: [67, 56, 202], textColor: 255, fontSize: 7 },
          columnStyles: { 4: { halign: "right" }, 3: { halign: "left" } },
          didParseCell: (data) => {
            if (data.section === "body" && travelSortedPdf.length && data.row.index === travelSortedPdf.length) {
              data.cell.styles.fillColor = [238, 242, 255];
              data.cell.styles.fontStyle = "bold";
              if (data.column.index === 3) data.cell.styles.halign = "right";
            }
          },
          margin: { left: marginX, right: marginX },
        });
        const noteY = doc.lastAutoTable.finalY + 4;
        doc.setFontSize(6.5);
        doc.setTextColor(148, 163, 184);
        doc.text(
          "Biaya perjalanan dinas sudah ikut dihitung di Total Anggaran, Total Realisasi, % Terpakai, Penghematan, dan Rasio Realisasi terhadap Net Sales di atas. Tidak ikut dihitung di Forecast rencana pembelian barang.",
          marginX, noteY, { maxWidth: pageW - marginX * 2 }
        );
      }

      let finalY = doc.lastAutoTable.finalY + 24;
      if (finalY > 260) { doc.addPage(); finalY = 24; }

      // Blok tanda tangan
      const signers = [
        ["Dibuat Oleh :", settings.signers?.dibuat || ""],
        ["Diketahui Oleh :", settings.signers?.diketahui || ""],
        ["Disetujui Oleh :", settings.signers?.disetujui || ""],
      ];
      const sigW = (pageW - marginX * 2) / 3;
      signers.forEach((s, i) => {
        const x = marginX + i * sigW;
        doc.setFontSize(8);
        doc.setFont("helvetica", "bold");
        doc.setTextColor(15, 23, 42);
        doc.text(s[0], x, finalY);
        doc.setDrawColor(15, 23, 42);
        doc.line(x, finalY + 18, x + sigW - 12, finalY + 18);
        doc.setFont("helvetica", "normal");
        doc.text(s[1], x, finalY + 22);
      });

      doc.save(`Laporan_Anggaran_${depLabel.replace(/\s+/g, "_")}_${currentYear}.pdf`);
      flashToast("PDF berhasil diunduh");
    } finally {
      setPdfLoading(false);
    }
  }, [department, monthlyData, currentYear, yearBudgetTotal, yearActualTotal, yearNetSalesTotal, yearSavingPct, yearPctTerpakaiYTD, yearRatio, currentTravel, travelBudgetTotal, travelUsedTotal, travelRemaining, settings, statusStyles, flashToast]);

  // Link operator dibuka: tampilkan HANYA form ambil barang
  if (ruteOperator) return <OperatorIssuePage dep={ruteOperator} />;

  if (!deptCheckDone) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50">
        <Loader2 className="w-6 h-6 animate-spin text-slate-400" />
      </div>
    );
  }

  if (!department) {
    return (
      <DepartmentLandingScreen
        onSelect={(id) => setDepartment(id)}
      />
    );
  }

  if (!ready) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50">
        <div className="flex items-center gap-3 text-slate-500">
          <Loader2 className="w-5 h-5 animate-spin" />
          <span className="font-medium">Memuat data {(DEPARTMENTS.find((d) => d.id === department) || {}).label || department}...</span>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gradient-to-b from-slate-50 to-slate-100 font-sans text-slate-800">
      {/* Top bar */}
      <header className="bg-slate-900 text-slate-50 sticky top-0 z-20 shadow-lg">
        <div className="max-w-6xl mx-auto px-4 sm:px-6 py-3 sm:py-4 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 sm:gap-3">
            <div className="w-9 h-9 sm:w-11 sm:h-11 rounded-xl bg-white shadow-sm flex items-center justify-center shrink-0">
              <img src={BRAND.logo} alt={BRAND.appName} className="w-6 h-6 sm:w-8 sm:h-8 object-contain" />
            </div>
            <div>
              <h1 className="text-xl sm:text-2xl md:text-3xl leading-none">
                <WavingAppName className="font-black tracking-tight text-blue-400" />
              </h1>
              <p className="block text-[9px] sm:text-[10px] text-slate-400 font-semibold uppercase tracking-[0.1em] sm:tracking-[0.15em] mt-1 leading-snug">
                {BRAND.appLongName}
              </p>
            </div>
          </div>
          <div className="flex items-center gap-2 sm:gap-3 flex-wrap justify-start sm:justify-end">
            <div className="relative">
              <button
                onClick={() => setShowDeptMenu((s) => !s)}
                className="flex items-center gap-1.5 sm:gap-2 bg-slate-800 hover:bg-slate-700 border border-slate-700 text-white text-xs sm:text-sm font-bold px-2.5 sm:px-3.5 py-1.5 sm:py-2 rounded-lg transition-colors max-w-[150px] sm:max-w-none"
                title={t("Ganti departemen")}
              >
                <span className="truncate">{pilih(lang, (DEPARTMENTS.find((d) => d.id === department) || {}).label, (DEPARTMENTS.find((d) => d.id === department) || {}).labelEn)}</span>
                <ChevronDown className={`w-4 h-4 text-teal-400 shrink-0 transition-transform ${showDeptMenu ? "rotate-180" : ""}`} />
              </button>

              {showDeptMenu && (() => {
                const menuItems = (
                  <>
                    <p className="px-3.5 py-1.5 text-[10px] font-bold text-slate-400 uppercase tracking-wide">{t("Pilih Departemen")}</p>
                    {DEPARTMENTS.map((d) => (
                      <button
                        key={d.id}
                        onClick={() => { setDepartment(d.id); setShowDeptMenu(false); }}
                        className={`w-full text-left px-3.5 py-2.5 text-sm font-semibold flex items-center justify-between ${
                          department === d.id ? "bg-teal-50 text-teal-700" : "text-slate-700 hover:bg-slate-50"
                        }`}
                      >
                        {pilih(lang, d.label, d.labelEn)}
                        {department === d.id && <CheckCircle2 className="w-4 h-4 text-teal-600 shrink-0" />}
                      </button>
                    ))}
                    <div className="border-t border-slate-100 mt-1.5 pt-1.5">
                      <button
                        onClick={() => { goToLandingScreen(); setShowDeptMenu(false); }}
                        className="w-full text-left px-3.5 py-2.5 text-xs font-semibold text-slate-400 hover:bg-slate-50 hover:text-slate-600"
                      >
                        {t("← Tampilkan halaman Pilih Departemen")}

                      </button>
                    </div>
                  </>
                );
                return (
                  <>
                    <div className="fixed inset-0 z-30" onClick={() => setShowDeptMenu(false)} />
                    {/* Mobile: panel mengambang di tengah layar, TIDAK mengikuti posisi tombol
                        (posisi tombol berubah-ubah tergantung panjang nama departemen aktif,
                        jadi anchoring ke tombol bikin dropdown kepotong untuk nama yang pendek/panjang) */}
                    <div className="sm:hidden fixed left-4 right-4 top-24 max-w-xs mx-auto bg-white rounded-xl shadow-2xl border border-slate-200 py-1.5 z-40">
                      {menuItems}
                    </div>
                    {/* Tablet/Desktop: dropdown biasa menempel ke tombol, ruang lebih lega */}
                    <div className="hidden sm:block absolute right-0 top-full mt-2 w-64 bg-white rounded-xl shadow-2xl border border-slate-200 py-1.5 z-40">
                      {menuItems}
                    </div>
                  </>
                );
              })()}
            </div>
            <div className="w-px h-6 bg-slate-700 hidden sm:block" />
            {department !== "quality" && (
              <div className="flex items-center gap-2 sm:gap-3 flex-wrap">
                <div className="relative">
                  <select
                    value={currentYear || ""}
                    onChange={(e) => {
                      if (e.target.value === "__add__") { setShowAddYear(true); return; }
                      setCurrentYear(parseInt(e.target.value, 10));
                    }}
                    // Lebar dipatok. Tanpa ini, lebar select mengikuti pilihan terpanjang di
                    // dalamnya ("+ Tambah tahun..." vs "+ Add year..."), sehingga baris
                    // kendali bergeser — bahkan turun ke baris kedua — saat bahasa diganti.
                    className="w-24 sm:w-28 appearance-none bg-slate-800 border border-slate-700 text-slate-50 rounded-lg pl-3 sm:pl-4 pr-8 sm:pr-9 py-1.5 sm:py-2 text-xs sm:text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-teal-500 cursor-pointer"
                  >
                    {years.map((y) => <option key={y} value={y}>{y}</option>)}
                    <option value="__add__">{t("+ Tambah tahun...")}</option>
                  </select>
                  <ChevronDown className="w-4 h-4 absolute right-2 sm:right-2.5 top-1/2 -translate-y-1/2 pointer-events-none text-slate-400" />
                </div>
                <div className="flex items-center gap-2 sm:gap-3 shrink-0">
                  <SaklarBahasa ringkas />
                  <button
                    onClick={exportExcel}
                    title={t("Export Excel")}
                    className="flex items-center gap-1.5 sm:gap-2 bg-teal-600 hover:bg-teal-500 transition-colors text-white text-xs sm:text-sm font-semibold px-2.5 sm:px-4 py-1.5 sm:py-2 rounded-lg shadow-sm shadow-teal-900/30"
                  >
                    <Download className="w-4 h-4 shrink-0" /> <span className="hidden sm:inline">{t("Export Excel")}</span>
                  </button>
                  <button
                    onClick={exportPDF}
                    disabled={pdfLoading}
                    title={t("Export PDF")}
                    className="flex items-center gap-1.5 sm:gap-2 bg-slate-700 hover:bg-slate-600 disabled:opacity-60 disabled:cursor-wait transition-colors text-white text-xs sm:text-sm font-semibold px-2.5 sm:px-4 py-1.5 sm:py-2 rounded-lg shadow-sm"
                  >
                    {pdfLoading ? <Loader2 className="w-4 h-4 animate-spin shrink-0" /> : <FileText className="w-4 h-4 shrink-0" />}
                    <span className="hidden sm:inline">{pdfLoading ? "Menyiapkan PDF..." : "Export PDF"}</span>
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>

        {showAddYear && department !== "quality" && (
          <div className="max-w-6xl mx-auto px-4 sm:px-6 pb-4 flex items-center gap-2">
            <input
              autoFocus
              type="number"
              placeholder={t("cth. 2027")}
              value={newYearInput}
              onChange={(e) => setNewYearInput(e.target.value)}
              onKeyDown={(e) => { if (e.key === "Enter") addYear(newYearInput); }}
              className="bg-slate-800 border border-slate-700 rounded-lg px-3 py-1.5 text-sm w-28 sm:w-32 focus:outline-none focus:ring-2 focus:ring-teal-500"
            />
            <button onClick={() => addYear(newYearInput)} className="bg-teal-600 hover:bg-teal-500 text-white text-sm font-semibold px-3 py-1.5 rounded-lg">{t("Tambah")}</button>
            <button onClick={() => { setShowAddYear(false); setNewYearInput(""); }} className="text-slate-400 hover:text-slate-200 text-sm px-2">{t("Batal")}</button>
          </div>
        )}

        {/* Tabs */}
        {department !== "quality" && (
          <div className="max-w-6xl mx-auto px-4 sm:px-6 flex gap-1 border-t border-slate-800 overflow-x-auto">
            {[
              { id: "dashboard", label: t("Dashboard") },
              { id: "budget", label: t("Anggaran") },
              { id: "purchases", label: t("Pembelian") },
              { id: "travel", label: t("Perjalanan Dinas") },
              { id: "stock", label: t("Stok") },
              { id: "request", label: t("Request") },
              { id: "forecast", label: t("Forecast") },
            ].map((t) => (
              <button
                key={t.id}
                onClick={() => setTab(t.id)}
                className={`relative px-3 sm:px-4 py-2.5 sm:py-3 text-xs sm:text-sm font-semibold border-b-2 transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 ${
                  tab === t.id ? "border-teal-500 text-white" : "border-transparent text-slate-400 hover:text-slate-200"
                }`}
              >
                {t.label}
                {t.id === "purchases" && pendingRequestCount > 0 && (
                  <span className="bg-amber-500 text-slate-900 text-[10px] font-bold px-1.5 py-0.5 rounded-full leading-none">{pendingRequestCount}</span>
                )}
                {t.id === "stock" && stockNeedOrderCount > 0 && (
                  <span className="bg-red-500 text-white text-[10px] font-bold px-1.5 py-0.5 rounded-full leading-none">{stockNeedOrderCount}</span>
                )}
              </button>
            ))}
          </div>
        )}
      </header>

      <main className="max-w-6xl mx-auto px-4 sm:px-6 py-6 sm:py-8">
        {department === "quality" && <QualityDashboard flashToast={flashToast} />}
        {department !== "quality" && tab === "dashboard" && (
          <DashboardTab
            monthlyData={monthlyData}
            statusStyles={statusStyles}
            yearBudgetTotal={yearBudgetTotal}
            yearActualTotal={yearActualTotal}
            yearNetSalesTotal={yearNetSalesTotal}
            yearRatio={yearRatio}
            yearSavingPct={yearSavingPct}
            yearPctTerpakaiYTD={yearPctTerpakaiYTD}
            effectiveCutoff={effectiveCutoff}
            settings={settings}
            setSettings={(s) => { setSettings(s); persistSettings(s); }}
            currentYear={currentYear}
            receivedCount={receivedCount}
            pendingCount={pendingCount}
            travelBudgetTotal={travelBudgetTotal}
            travelUsedTotal={travelUsedTotal}
            travelRemaining={travelRemaining}
            travelPctUsed={travelPctUsed}
            travelTripCount={travelTripCount}
            stockLevels={stockLevels}
            stockAlerts={stockAlerts}
            stockNeedOrderCount={stockNeedOrderCount}
            stockItemCount={stockItemCount}
            goToStock={() => setTab("stock")}
          />
        )}

        {department !== "quality" && tab === "budget" && (
          <BudgetTab
            categories={currentBudget.categories}
            addCategory={addCategory}
            removeCategory={removeCategory}
            setCategoryField={setCategoryField}
            setCategoryMonth={setCategoryMonth}
            monthlyData={monthlyData}
            yearBudgetTotal={yearBudgetTotal}
            netSales={currentNetSales}
            setNetSalesMonth={setNetSalesMonth}
            yearNetSalesTotal={yearNetSalesTotal}
            travelBudgetTotal={travelBudgetTotal}
            setTravelBudget={setTravelBudget}
            travelUsedTotal={travelUsedTotal}
            travelRemaining={travelRemaining}
            currentYear={currentYear}
          />
        )}

        {department !== "quality" && tab === "purchases" && (
          <PurchasesTab
            form={form}
            setForm={setForm}
            addExpense={addExpense}
            expenses={currentExpenses}
            removeExpense={removeExpense}
            updateExpenseField={updateExpenseField}
            replaceExpense={replaceExpense}
            yearActualTotal={goodsActualTotal}
            receivedCount={receivedCount}
            pendingCount={pendingCount}
            currentYear={currentYear}
            requests={currentRequests}
            approveRequest={approveRequest}
            rejectRequest={rejectRequest}
          />
        )}

        {department !== "quality" && tab === "travel" && (
          <TravelTab
            travelExpenses={currentTravel.expenses}
            travelBudgetTotal={travelBudgetTotal}
            setTravelBudget={setTravelBudget}
            travelUsedTotal={travelUsedTotal}
            travelRemaining={travelRemaining}
            travelPctUsed={travelPctUsed}
            addTravelExpense={addTravelExpense}
            updateTravelExpense={updateTravelExpense}
            removeTravelExpense={removeTravelExpense}
            currentYear={currentYear}
          />
        )}

        {department !== "quality" && tab === "stock" && (
          <StockTab
            stockLevels={stockLevels}
            stockAlerts={stockAlerts}
            stockHistory={stockHistory}
            awaitingReceiptRows={awaitingReceiptRows}
            stockStartDate={stockStartDate}
            setStockStartDate={setStockStartDate}
            preStartPendingCount={preStartPendingCount}
            addOpnameStock={addOpnameStock}
            issueStock={issueStock}
            setStockMinimum={setStockMinimum}
            setStockPack={setStockPack}
            removeStockItem={removeStockItem}
            removeStockMovement={removeStockMovement}
            removeOperatorIssue={removeOperatorIssue}
            goToPurchases={() => setTab("purchases")}
            department={department}
          />
        )}

        {department !== "quality" && tab === "request" && (
          <RequestTab
            requests={currentRequests}
            addRequest={addRequest}
            deleteRequest={deleteRequest}
            currentYear={currentYear}
          />
        )}

        {department !== "quality" && tab === "forecast" && (
          <ForecastTab
            expensesByYear={expensesByYear}
            years={years}
            addRequest={addRequest}
            flashToast={flashToast}
            department={department}
            settings={settings}
            setSettings={setSettings}
          />
        )}
      </main>

      {saving && (
        <div className="fixed bottom-5 left-5 flex items-center gap-2 bg-slate-900 text-slate-200 text-xs font-medium px-3 py-2 rounded-lg shadow-lg">
          <Loader2 className="w-3.5 h-3.5 animate-spin" /> Menyimpan...
        </div>
      )}
      {toast && (
        <div className="fixed bottom-5 right-5 bg-slate-900 text-white text-sm font-medium px-4 py-2.5 rounded-lg shadow-lg">
          {toast}
        </div>
      )}
    </div>
  );
}

// ============================================================
// DASHBOARD TAB
// ============================================================
function DashboardTab({ monthlyData, statusStyles, yearBudgetTotal, yearActualTotal, yearNetSalesTotal, yearRatio, yearSavingPct, yearPctTerpakaiYTD, effectiveCutoff, settings, setSettings, currentYear, receivedCount, pendingCount, travelBudgetTotal, travelUsedTotal, travelRemaining, travelPctUsed, travelTripCount, stockLevels, stockAlerts, stockNeedOrderCount, stockItemCount, goToStock }) {
  const { t, tf } = useBahasa();
  const [showSettings, setShowSettings] = useState(false);
  const now = new Date();
  const isCurrentYear = now.getFullYear() === currentYear;
  const currentMonthIdx = now.getMonth();

  const overallStatus = yearActualTotal === 0 ? "green" : (yearSavingPct < 0 ? "red" : (yearSavingPct < 100 - settings.redPct ? "yellow" : "green"));
  const insight = yearBudgetTotal === 0
    ? t("Belum ada anggaran diinput untuk tahun ini — mulai isi di tab Anggaran ya.")
    : yearSavingPct >= 0
      ? tf("Kabar baik! Sejauh ini (s/d {bulan}) pengeluaran masih hemat {persen}% dari anggaran tahun berjalan.", { bulan: monthName(effectiveCutoff), persen: yearSavingPct.toFixed(1) })
      : `Perhatian, pengeluaran s/d ${monthName(effectiveCutoff)} sudah melebihi anggaran sebesar ${Math.abs(yearSavingPct).toFixed(1)}% — perlu ditinjau.`;

  return (
    <div className="space-y-6">
      {/* Friendly greeting / insight banner */}
      <div className={`rounded-2xl p-5 flex items-start gap-4 border ${
        overallStatus === "red" ? "bg-red-50 border-red-200" : overallStatus === "yellow" ? "bg-amber-50 border-amber-200" : "bg-emerald-50 border-emerald-200"
      }`}>
        <div className={`w-11 h-11 rounded-full flex items-center justify-center shrink-0 ${
          overallStatus === "red" ? "bg-red-500" : overallStatus === "yellow" ? "bg-amber-500" : "bg-emerald-500"
        }`}>
          {overallStatus === "red" ? <XCircle className="w-6 h-6 text-white" /> : overallStatus === "yellow" ? <AlertTriangle className="w-6 h-6 text-white" /> : <CheckCircle2 className="w-6 h-6 text-white" />}
        </div>
        <div>
          <p className="font-bold text-slate-800">{tf("Halo! Begini ringkasan anggaran produksi tahun {tahun}", { tahun: currentYear })}</p>
          <p className="text-sm text-slate-600 mt-0.5">{insight}</p>
        </div>
      </div>

      {/* Summary cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <SummaryCard label={t("Total Anggaran (1 Tahun)")} value={idr(yearBudgetTotal)} tone="slate" />
        <SummaryCard label={t("Total Realisasi")} value={idr(yearActualTotal)} tone="slate" />
        <SummaryCard label={t("Total Net Sales (1 Tahun)")} value={idr(yearNetSalesTotal)} tone="slate" icon={TrendingUp} />
        <SummaryCard
          label={`Penghematan (YTD s/d ${monthName(effectiveCutoff)})`}
          value={`${yearSavingPct.toFixed(1)}%`}
          tone={yearSavingPct >= 0 ? "emerald" : "red"}
          icon={yearSavingPct >= 0 ? TrendingDown : TrendingUp}
        />
      </div>
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <SummaryCard label={tf("% Terpakai YTD (s/d {bulan})", { bulan: monthName(effectiveCutoff) })} value={`${yearPctTerpakaiYTD.toFixed(1)}%`} tone="slate" />
        <SummaryCard label={t("Rasio Realisasi terhadap Net Sales (YTD)")} value={`${yearRatio.toFixed(2)}%`} tone="slate" />
        <SummaryCard label={t("Barang Diterima")} value={receivedCount} tone="emerald" icon={PackageCheck} />
        <SummaryCard label={t("Menunggu Receipt")} value={pendingCount} tone="amber" icon={Clock} />
      </div>
      <p className="text-xs text-slate-400 -mt-2">
        {tf("Catatan: Total Anggaran & Total Net Sales di atas adalah jumlah 1 tahun penuh (Jan-Des). Metrik berlabel YTD hanya menghitung bulan yang sudah berjalan (s/d {bulan} — dihitung otomatis dari tanggal hari ini), supaya bulan yang belum terjadi tidak ikut menggeser hasilnya. Semua angka di atas sudah termasuk Perjalanan Dinas (anggaran tahunannya dibagi rata 12 bulan); Forecast tetap tidak memakainya.", { bulan: monthName(effectiveCutoff) })}
      </p>

      {/* ---------- PERJALANAN DINAS (pos anggaran terpisah) ---------- */}
      <div className="bg-white border border-indigo-200 rounded-2xl p-5 shadow-sm">
        <div className="flex items-center justify-between flex-wrap gap-2 mb-4">
          <div className="flex items-center gap-2">
            <div className="w-9 h-9 rounded-lg bg-indigo-50 flex items-center justify-center shrink-0">
              <Plane className="w-5 h-5 text-indigo-600" />
            </div>
            <div>
              <h3 className="font-bold text-slate-800">{tf("Perjalanan Dinas {tahun}", { tahun: currentYear })}</h3>
              <p className="text-xs text-slate-400">{t("Sudah termasuk dalam Total Anggaran & Total Realisasi di atas — rincian per perjalanan ada di tab Perjalanan Dinas")}</p>
            </div>
          </div>
          <span className="flex items-center gap-1 bg-indigo-50 text-indigo-700 border border-indigo-200 text-xs font-semibold px-2.5 py-1 rounded-full">
            {tf("{jumlah} perjalanan", { jumlah: travelTripCount })}
          </span>
        </div>

        {travelBudgetTotal === 0 && travelUsedTotal === 0 ? (
          <p className="text-sm text-slate-400 bg-slate-50 rounded-lg px-4 py-6 text-center">
            {t("Anggaran perjalanan dinas belum diisi. Isi di tab Anggaran, lalu catat pengeluarannya di tab Pembelian.")}
          </p>
        ) : (
          <>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 mb-4">
              <SummaryCard label={t("Anggaran Dinas (1 Tahun)")} value={idr(travelBudgetTotal)} tone="slate" />
              <SummaryCard label={t("Terpakai")} value={idr(travelUsedTotal)} tone="slate" icon={Plane} />
              <SummaryCard
                label={t(travelRemaining < 0 ? "Melebihi Anggaran" : "Sisa Anggaran")}
                value={idr(Math.abs(travelRemaining))}
                tone={travelRemaining < 0 ? "red" : "emerald"}
                icon={travelRemaining < 0 ? TrendingUp : TrendingDown}
              />
              <SummaryCard
                label={t("% Anggaran Dinas Terpakai")}
                value={`${travelPctUsed.toFixed(1)}%`}
                tone={travelPctUsed >= 100 ? "red" : travelPctUsed >= 80 ? "amber" : "slate"}
              />
            </div>
            <div className="h-3 bg-slate-100 rounded-full overflow-hidden">
              <div
                className={`h-full rounded-full transition-all duration-500 ${travelPctUsed >= 100 ? "bg-red-500" : travelPctUsed >= 80 ? "bg-amber-500" : "bg-indigo-500"}`}
                style={{ width: `${Math.min(100, travelPctUsed)}%` }}
              />
            </div>
            {travelRemaining < 0 && (
              <p className="text-xs text-red-600 font-semibold mt-2">
                ⚠️ Pengeluaran perjalanan dinas sudah melebihi anggaran sebesar {idr(Math.abs(travelRemaining))}.
              </p>
            )}
          </>
        )}
      </div>

      {/* ---------- MONITORING STOK ---------- */}
      <div className={`rounded-2xl border p-4 sm:p-5 shadow-sm ${stockNeedOrderCount > 0 ? "bg-amber-50/50 border-amber-300" : "bg-white border-teal-200"}`}>
        <div className="flex items-center justify-between flex-wrap gap-3 mb-4">
          <div className="flex items-center gap-2.5">
            <span className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 ${stockNeedOrderCount > 0 ? "bg-amber-100" : "bg-teal-100"}`}>
              <Boxes className={`w-5 h-5 ${stockNeedOrderCount > 0 ? "text-amber-700" : "text-teal-700"}`} />
            </span>
            <div>
              <h3 className="font-bold text-slate-800">{t("Monitoring Stok")}</h3>
              <p className="text-xs text-slate-400">{t("Berjalan lintas tahun — rinciannya ada di tab Stok")}</p>
            </div>
          </div>
          <button onClick={goToStock} className="text-xs font-semibold text-teal-700 hover:text-teal-600 shrink-0">
            {t("Buka tab Stok →")}

          </button>
        </div>

        {stockItemCount === 0 ? (
          <p className="text-sm text-slate-500 bg-white border border-slate-200 rounded-xl px-3 py-2.5">
            {t("Belum ada barang di stok. Buka tab Stok lalu terima barang dari daftar pembelian untuk mulai memantau.")}
          </p>
        ) : (
          <>
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
              <SummaryCard label={t("Jenis Barang")} value={String(stockItemCount)} tone="slate" />
              <SummaryCard label={t("Stok Aman")} value={String(stockLevels.filter((r) => r.status === "aman").length)} tone="emerald" />
              <SummaryCard label={t("Perlu Order")} value={String(stockLevels.filter((r) => r.status === "order").length)} tone="amber" />
              <SummaryCard label={t("Habis")} value={String(stockLevels.filter((r) => r.status === "habis" || r.status === "minus").length)} tone="red" />
            </div>
            {stockAlerts.length > 0 && (
              <div className="mt-4">
                <p className="text-xs font-semibold text-amber-800 uppercase tracking-wide mb-2">
                  Perlu segera diorder
                </p>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
                  {stockAlerts.slice(0, 6).map((r) => (
                    <div key={r.id} className="bg-white border border-amber-200 rounded-xl px-3 py-2">
                      <p className="font-semibold text-slate-800 text-sm leading-tight">{r.name}</p>
                      <p className="text-xs text-slate-500 mt-0.5">
                        {t("Sisa")}
 <b className={r.onHand <= 0 ? "text-red-600" : "text-amber-700"}>{r.onHand} {r.unit}</b>
                        {r.minStock > 0 && <> · min {r.minStock}</>}
                      </p>
                    </div>
                  ))}
                </div>
                {stockAlerts.length > 6 && (
                  <p className="text-xs text-slate-500 mt-2">dan {stockAlerts.length - 6} barang lainnya</p>
                )}
              </div>
            )}
          </>
        )}
      </div>

      {/* Threshold & signer settings */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
        <button onClick={() => setShowSettings((s) => !s)} className="text-sm font-semibold text-slate-600 flex items-center gap-1.5">
          <AlertCircle className="w-4 h-4" /> {t("Atur ambang batas alert & penandatangan laporan")} {showSettings ? "▲" : "▼"}
        </button>
        {showSettings && (
          <div className="mt-3 space-y-4 text-sm">
            <div className="flex flex-wrap gap-6">
              <label className="flex items-center gap-2">
                <span className="text-amber-700 font-semibold">{t("🟡 Kuning mulai dari")}</span>
                <input type="number" value={settings.yellowPct} onChange={(e) => setSettings({ ...settings, yellowPct: num(e.target.value) })} className="w-16 border border-slate-300 rounded px-2 py-1" />
                <span className="text-slate-500">%</span>
              </label>
              <label className="flex items-center gap-2">
                <span className="text-red-700 font-semibold">{t("🔴 Merah mulai dari")}</span>
                <input type="number" value={settings.redPct} onChange={(e) => setSettings({ ...settings, redPct: num(e.target.value) })} className="w-16 border border-slate-300 rounded px-2 py-1" />
                <span className="text-slate-500">%</span>
              </label>
              <p className="text-slate-400 text-xs self-center">{t("dari persentase pemakaian anggaran bulanan")}</p>
            </div>
            <div className="pt-3 border-t border-slate-100">
              <p className="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">{t("Jabatan penandatangan (untuk laporan Excel & PDF)")}</p>
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <label className="block">
                  <span className="text-xs text-slate-500">{t("Dibuat Oleh")}</span>
                  <input value={settings.signers?.dibuat || ""} onChange={(e) => setSettings({ ...settings, signers: { ...settings.signers, dibuat: e.target.value } })} className="w-full border border-slate-300 rounded px-2 py-1.5 mt-0.5" />
                </label>
                <label className="block">
                  <span className="text-xs text-slate-500">{t("Diketahui Oleh")}</span>
                  <input value={settings.signers?.diketahui || ""} onChange={(e) => setSettings({ ...settings, signers: { ...settings.signers, diketahui: e.target.value } })} className="w-full border border-slate-300 rounded px-2 py-1.5 mt-0.5" />
                </label>
                <label className="block">
                  <span className="text-xs text-slate-500">{t("Disetujui Oleh")}</span>
                  <input value={settings.signers?.disetujui || ""} onChange={(e) => setSettings({ ...settings, signers: { ...settings.signers, disetujui: e.target.value } })} className="w-full border border-slate-300 rounded px-2 py-1.5 mt-0.5" />
                </label>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Monthly trend chart — professional overview */}
      <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm">
        <h2 className="font-bold text-slate-800 mb-1">{t("Tren Anggaran, Realisasi & Net Sales")}</h2>
        <p className="text-xs text-slate-400 mb-4">{tf("Perbandingan bulanan sepanjang tahun {tahun}", { tahun: currentYear })}</p>
        <MonthlyTrendChart monthlyData={monthlyData} />
      </div>

      {/* Monthly cards grid — friendlier signature element */}
      <div>
        <h2 className="font-bold text-slate-800 mb-3">{t("Realisasi vs Anggaran per Bulan")}</h2>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
          {monthlyData.map((m) => {
            const style = statusStyles[m.status];
            const StatusIcon = style.icon;
            const widthPct = m.budget > 0 ? Math.min(100, m.pct) : (m.actual > 0 ? 100 : 0);
            const isNow = isCurrentYear && m.monthIdx === currentMonthIdx;
            return (
              <div key={m.label} className={`bg-white rounded-2xl p-4 border shadow-sm transition-all hover:shadow-md ${isNow ? `ring-2 ${style.ring} border-transparent` : "border-slate-200"}`}>
                <div className="flex items-center justify-between mb-2">
                  <div className="flex items-center gap-1.5">
                    <span className="font-bold text-slate-800">{m.month}</span>
                    {isNow && <span className="text-[10px] font-bold text-teal-600 bg-teal-50 px-1.5 py-0.5 rounded-full">{t("BULAN INI")}</span>}
                  </div>
                  <StatusIcon className={`w-5 h-5 ${style.iconColor}`} />
                </div>
                <div className="h-2.5 bg-slate-100 rounded-full overflow-hidden mb-2.5">
                  <div className={`h-full ${style.bar} transition-all duration-500 rounded-full`} style={{ width: `${widthPct}%` }} />
                </div>
                <div className="flex justify-between text-xs text-slate-500 mb-2">
                  <span>{idr(m.actual)}</span>
                  <span>{tf("dari {nilai}", { nilai: idr(m.budget) })}</span>
                </div>
                <div className="flex items-center justify-between">
                  <span className={`text-xs font-semibold px-2 py-0.5 rounded-full border ${style.chip}`}>{t(style.label)} · {m.pct.toFixed(0)}%</span>
                  <span className={`text-xs font-semibold ${m.savingPct >= 0 ? "text-emerald-600" : "text-red-600"}`}>
                    {m.savingPct >= 0 ? t("hemat ") : t("lebih ")}{Math.abs(m.savingPct).toFixed(0)}%
                  </span>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}


function SummaryCard({ label, value, tone, icon: Icon }) {
  // Angka rupiah bisa sampai belasan karakter ("Rp 259.851.311.806"). Tanpa
  // penyesuaian, teksnya patah tepat setelah "Rp". Ukuran huruf dikecilkan
  // mengikuti panjang teks, dan pemenggalan baris dimatikan.
  const teks = String(value ?? "");
  const ukuran =
    teks.length > 19 ? "text-lg" : teks.length > 15 ? "text-xl" : "text-2xl";
  const toneMap = {
    slate: "text-slate-800",
    emerald: "text-emerald-600",
    red: "text-red-600",
    amber: "text-amber-600",
  };
  return (
    <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm hover:shadow-md transition-shadow">
      <p className="text-xs uppercase tracking-wide text-slate-400 font-semibold">{label}</p>
      <div className="flex items-center gap-2 mt-1.5 min-w-0">
        {Icon && <Icon className={`w-5 h-5 shrink-0 ${toneMap[tone]}`} />}
        <p className={`${ukuran} font-bold whitespace-nowrap tabular-nums ${toneMap[tone]}`}>
          {value}
        </p>
      </div>
    </div>
  );
}

function CustomChartTooltip({ active, payload, label }) {
  if (!active || !payload || !payload.length) return null;
  return (
    <div className="bg-slate-900 text-white rounded-lg px-3 py-2 text-xs shadow-xl">
      <p className="font-bold mb-1">{label}</p>
      {payload.map((p) => (
        <p key={p.dataKey} style={{ color: p.color }}>
          {p.name}: {idr(p.value)}
        </p>
      ))}
    </div>
  );
}

function MonthlyTrendChart({ monthlyData }) {
  const { t } = useBahasa();
  const data = monthlyData.map((m) => ({
    label: m.label,
    Anggaran: m.budget,
    Realisasi: m.actual,
    "Net Sales": m.netSales,
  }));
  return (
    <div style={{ width: "100%", height: 320 }}>
      <ResponsiveContainer>
        <ComposedChart data={data} margin={{ top: 8, right: 12, left: 0, bottom: 0 }}>
          <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" vertical={false} />
          <XAxis dataKey="label" tick={{ fontSize: 12, fill: "#64748B" }} axisLine={{ stroke: "#E2E8F0" }} tickLine={false} />
          <YAxis tick={{ fontSize: 11, fill: "#94A3B8" }} axisLine={false} tickLine={false} tickFormatter={(v) => (v >= 1000000 ? `${(v / 1000000).toFixed(0)}jt` : v)} />
          <Tooltip content={<CustomChartTooltip />} />
          <Legend wrapperStyle={{ fontSize: 12 }} />
          <Bar name={t("Anggaran")} dataKey="Anggaran" fill="#CBD5E1" radius={[4, 4, 0, 0]} barSize={18} />
          <Bar name={t("Realisasi")} dataKey="Realisasi" fill="#0D9488" radius={[4, 4, 0, 0]} barSize={18} />
          <Line type="monotone" dataKey="Net Sales" stroke="#F59E0B" strokeWidth={2.5} dot={{ r: 3, fill: "#F59E0B" }} />
        </ComposedChart>
      </ResponsiveContainer>
    </div>
  );
}

// ============================================================
// BUDGET TAB (Anggaran)
// ============================================================
function BudgetTab({ categories, addCategory, removeCategory, setCategoryField, setCategoryMonth, monthlyData, yearBudgetTotal, netSales, setNetSalesMonth, yearNetSalesTotal, travelBudgetTotal, setTravelBudget, travelUsedTotal, travelRemaining, currentYear }) {
  const { t, tf } = useBahasa();
  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="font-bold text-slate-800 text-lg">{t("Usulan Anggaran Calendarized")}</h2>
          <p className="text-sm text-slate-400">{t("Maksimal biaya yang boleh dikeluarkan tiap bulan, per akun/kebutuhan")}</p>
        </div>
        <button onClick={addCategory} className="flex items-center gap-1.5 bg-slate-900 hover:bg-slate-700 text-white text-sm font-semibold px-3.5 py-2 rounded-lg">
          <Plus className="w-4 h-4" /> {t("Tambah Baris")}
</button>
      </div>

      <div className="bg-white border border-slate-200 rounded-2xl overflow-x-auto shadow-sm">
        <table className="w-full text-sm min-w-[1200px]">
          <thead>
            <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wide">
              <th className="text-left px-3 py-3 font-semibold w-24">{t("Akun")}</th>
              <th className="text-left px-3 py-3 font-semibold w-48">{t("Mata Anggaran")}</th>
              {MONTHS.map((m) => <th key={m} className="text-right px-2 py-3 font-semibold w-24">{m}</th>)}
              <th className="text-right px-3 py-3 font-semibold w-28">{t("Total")}</th>
              <th className="w-10"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {categories.map((c) => {
              const total = c.months.reduce((s, v) => s + num(v), 0);
              return (
                <tr key={c.id} className="hover:bg-slate-50/60">
                  <td className="px-3 py-1.5">
                    <input value={c.akun} onChange={(e) => setCategoryField(c.id, "akun", e.target.value)} placeholder="52440002" className="w-full border border-slate-200 rounded px-2 py-1.5 text-xs focus:outline-none focus:ring-2 focus:ring-teal-500" />
                  </td>
                  <td className="px-3 py-1.5">
                    <input value={c.name} onChange={(e) => setCategoryField(c.id, "name", e.target.value)} placeholder={t("Nama kebutuhan")} className="w-full border border-slate-200 rounded px-2 py-1.5 focus:outline-none focus:ring-2 focus:ring-teal-500" />
                  </td>
                  {c.months.map((v, i) => (
                    <td key={i} className="px-1.5 py-1.5">
                      <input
                        type="number"
                        value={v || ""}
                        onChange={(e) => setCategoryMonth(c.id, i, e.target.value)}
                        placeholder="0"
                        className="w-full text-right border border-slate-200 rounded px-2 py-1.5 text-xs focus:outline-none focus:ring-2 focus:ring-teal-500"
                      />
                    </td>
                  ))}
                  <td className="px-3 py-1.5 text-right font-semibold text-slate-700">{idr(total)}</td>
                  <td className="px-2 text-center">
                    <button onClick={() => removeCategory(c.id)} className="text-slate-300 hover:text-red-500">
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </td>
                </tr>
              );
            })}
            {categories.length === 0 && (
              <tr>
                <td colSpan={16} className="text-center py-10 text-slate-400 text-sm">
                  {t("Belum ada baris anggaran. Klik \"Tambah Baris\" untuk mulai input.")}

                </td>
              </tr>
            )}
            {/* Baris perjalanan dinas — bukan input per bulan; anggaran setahunnya dibagi
                rata 12 bulan supaya baris TOTAL sama persis dengan Total Anggaran di Dashboard */}
            {travelBudgetTotal > 0 && (
              <tr className="bg-indigo-50/50">
                <td className="px-3 py-2.5 text-xs text-indigo-400">—</td>
                <td className="px-3 py-2.5">
                  <span className="inline-flex items-center gap-1.5 text-sm font-semibold text-indigo-900">
                    <Plane className="w-3.5 h-3.5 text-indigo-500 shrink-0" /> {t("Perjalanan Dinas")}
</span>
                  <span className="block text-[10px] text-indigo-500/80">{t("anggaran tahunan ÷ 12")}</span>
                </td>
                {MONTHS.map((mo) => (
                  <td key={mo} className="px-2 py-2.5 text-right text-xs text-indigo-800">{idr(travelBudgetTotal / 12)}</td>
                ))}
                <td className="px-3 py-2.5 text-right text-xs font-bold text-indigo-900">{idr(travelBudgetTotal)}</td>
                <td></td>
              </tr>
            )}
          </tbody>
          {(categories.length > 0 || travelBudgetTotal > 0) && (
            <tfoot>
              <tr className="bg-slate-50 font-bold text-slate-800">
                <td className="px-3 py-3" colSpan={2}>TOTAL</td>
                {monthlyData.map((m) => (
                  <td key={m.label} className="px-2 py-3 text-right text-xs">{idr(m.budget)}</td>
                ))}
                <td className="px-3 py-3 text-right">{idr(yearBudgetTotal)}</td>
                <td></td>
              </tr>
            </tfoot>
          )}
        </table>
      </div>

      {/* Net Sales input — same monthly structure as the budget table */}
      <div>
        <div className="flex items-center justify-between mb-3">
          <div>
            <h2 className="font-bold text-slate-800 text-lg">{t("Net Sales")}</h2>
            <p className="text-sm text-slate-400">{t("Penjualan bersih tiap bulan, dipakai untuk hitung rasio realisasi terhadap net sales")}</p>
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-2xl overflow-x-auto shadow-sm">
          <table className="w-full text-sm min-w-[1200px]">
            <thead>
              <tr className="bg-teal-50 text-teal-700 text-xs uppercase tracking-wide">
                <th className="text-left px-3 py-3 font-semibold w-24" colSpan={2}>{t("Net Sales")}</th>
                {MONTHS.map((m) => <th key={m} className="text-right px-2 py-3 font-semibold w-24">{m}</th>)}
                <th className="text-right px-3 py-3 font-semibold w-28">{t("Total")}</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td className="px-3 py-2.5 font-semibold text-slate-700" colSpan={2}>{t("Net Sales")}</td>
                {netSales.map((v, i) => (
                  <td key={i} className="px-1.5 py-1.5">
                    <CurrencyInput compact value={v} onChange={(val) => setNetSalesMonth(i, val)} />
                  </td>
                ))}
                <td className="px-3 py-2.5 text-right font-bold text-teal-700">{idr(yearNetSalesTotal)}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {/* Anggaran Perjalanan Dinas — pos terpisah, bukan bagian dari anggaran barang */}
      <div>
        <div className="flex items-center gap-2 mb-3">
          <Plane className="w-5 h-5 text-indigo-600" />
          <div>
            <h2 className="font-bold text-slate-800 text-lg">{t("Anggaran Perjalanan Dinas")}</h2>
            <p className="text-sm text-slate-400">{tf("Total biaya perjalanan dinas untuk satu tahun ({tahun}). Ikut dihitung di Dashboard bersama anggaran barang (dibagi rata 12 bulan), tapi tidak ikut di Forecast.", { tahun: currentYear })}</p>
          </div>
        </div>
        <div className="bg-white border border-indigo-200 rounded-2xl p-5 shadow-sm">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4 items-end">
            <div>
              <label className="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-1.5 block">
                {t("Anggaran Setahun")}

              </label>
              <CurrencyInput value={travelBudgetTotal} onChange={(v) => setTravelBudget(v)} placeholder={t("Masukkan total anggaran dinas")} />
            </div>
            <div className="bg-slate-50 rounded-xl px-4 py-3">
              <p className="text-xs font-semibold text-slate-500 uppercase tracking-wide">{t("Sudah Terpakai")}</p>
              <p className="text-lg font-bold text-slate-800 mt-1">{idr(travelUsedTotal)}</p>
            </div>
            <div className={`rounded-xl px-4 py-3 ${travelRemaining < 0 ? "bg-red-50" : "bg-emerald-50"}`}>
              <p className={`text-xs font-semibold uppercase tracking-wide ${travelRemaining < 0 ? "text-red-600" : "text-emerald-700"}`}>
                {t(travelRemaining < 0 ? "Melebihi Anggaran" : "Sisa Anggaran")}
              </p>
              <p className={`text-lg font-bold mt-1 ${travelRemaining < 0 ? "text-red-700" : "text-emerald-700"}`}>
                {idr(Math.abs(travelRemaining))}
              </p>
            </div>
          </div>
          <p className="text-xs text-slate-400 mt-3">
            {t("Rincian pengeluarannya dicatat di tab Perjalanan Dinas — tiap pengeluaran otomatis mengurangi sisa anggaran di atas. Pos ini ikut dihitung di Dashboard, tapi tidak ikut di Forecast.")}
          </p>
        </div>
      </div>
    </div>
  );
}

// ============================================================
// PURCHASES TAB (Pembelian) — dikelompokkan per bulan, sortable,
// vendor, dan tetap editable walau sudah diterima
// ============================================================
const SORT_OPTIONS = [
  { id: "date_desc", label: "Tanggal terbaru" },
  { id: "date_asc", label: "Tanggal terlama" },
  { id: "name_asc", label: "Nama Barang A-Z" },
  { id: "name_desc", label: "Nama Barang Z-A" },
  { id: "total_desc", label: "Total tertinggi" },
  { id: "total_asc", label: "Total terendah" },
  { id: "vendor_asc", label: "Vendor A-Z" },
  { id: "status", label: "Belum diterima dulu" },
];

function sortItems(items, sortBy) {
  const arr = [...items];
  switch (sortBy) {
    case "date_asc": return arr.sort((a, b) => new Date(a.date) - new Date(b.date));
    case "name_asc": return arr.sort((a, b) => a.name.localeCompare(b.name));
    case "name_desc": return arr.sort((a, b) => b.name.localeCompare(a.name));
    case "total_desc": return arr.sort((a, b) => b.total - a.total);
    case "total_asc": return arr.sort((a, b) => a.total - b.total);
    case "vendor_asc": return arr.sort((a, b) => (a.vendor || "").localeCompare(b.vendor || ""));
    case "status": return arr.sort((a, b) => {
      const ar = a.receiptNo && a.receiptNo.trim() !== "" ? 1 : 0;
      const br = b.receiptNo && b.receiptNo.trim() !== "" ? 1 : 0;
      return ar - br;
    });
    case "date_desc":
    default: return arr.sort((a, b) => new Date(b.date) - new Date(a.date));
  }
}

function PurchasesTab({ form, setForm, addExpense, expenses, removeExpense, updateExpenseField, replaceExpense, yearActualTotal, receivedCount, pendingCount, currentYear, requests, approveRequest, rejectRequest }) {
  const { t, tf } = useBahasa();
  const [sortBy, setSortBy] = useState("date_desc");
  const [openMonths, setOpenMonths] = useState({});
  const [cari, setCari] = useState("");
  const [editingItem, setEditingItem] = useState(null);
  const [rejectingId, setRejectingId] = useState(null);
  const [rejectReasonText, setRejectReasonText] = useState("");
  const total = form.price && form.qty ? num(form.price) * num(form.qty) : 0;
  const now = new Date();
  const pendingRequests = (requests || []).filter((r) => r.status === "pending");

  const handleApprove = (req) => {
    approveRequest(req.id);
    setForm((f) => ({ ...f, name: req.productName, qty: String(req.qty) }));
  };
  const handleRejectConfirm = (id) => {
    if (!rejectReasonText.trim()) return;
    rejectRequest(id, rejectReasonText.trim());
    setRejectingId(null);
    setRejectReasonText("");
  };

  // Pencarian menembus grup bulan: barang yang cocok tetap muncul walaupun bulannya
  // sedang tertutup, dan bulan yang tidak punya hasil disembunyikan.
  const kataCari = cari.trim().toLowerCase();
  const cocok = (e) =>
    !kataCari ||
    [e.name, e.vendor, e.prNo, e.poNo, e.receiptNo]
      .some((v) => (v || "").toLowerCase().includes(kataCari));

  const groups = useMemo(() => {
    const out = [];
    for (let mi = 0; mi < 12; mi++) {
      const semua = expenses.filter((e) => {
        const d = new Date(e.date + "T00:00:00");
        return !isNaN(d) && d.getMonth() === mi;
      });
      if (semua.length === 0) continue;
      const items = semua.filter(cocok);
      if (kataCari && items.length === 0) continue;
      out.push({
        monthIdx: mi,
        label: MONTHS_FULL[mi],
        items: sortItems(items, sortBy),
        total: items.reduce((s, e) => s + num(e.total), 0),
        jumlahSemua: semua.length,
      });
    }
    return out;
  }, [expenses, sortBy, kataCari]);

  const totalHasilCari = groups.reduce((s, g) => s + g.items.length, 0);

  const isPastMonth = (mi) => {
    if (currentYear < now.getFullYear()) return true;
    if (currentYear > now.getFullYear()) return false;
    return mi < now.getMonth();
  };
  const isOpen = (mi) => (kataCari ? true : (openMonths[mi] !== undefined ? openMonths[mi] : !isPastMonth(mi)));
  const toggleMonth = (mi) => setOpenMonths((prev) => ({ ...prev, [mi]: !isOpen(mi) }));

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <h2 className="font-bold text-slate-800 text-lg">{t("Input & Kelola Pembelian Barang")}</h2>
          <p className="text-sm text-slate-400">{t("Dikelompokkan per bulan. Klik ikon")} <span className="font-semibold text-teal-600">{t("✎ Edit")}</span> {t("di baris barang untuk ubah vendor, No. Receipt, atau data lain — meski barang sudah diterima.")}</p>
        </div>
        <div className="flex gap-2 text-xs font-semibold">
          <span className="flex items-center gap-1 bg-emerald-50 text-emerald-700 border border-emerald-200 px-2.5 py-1 rounded-full"><PackageCheck className="w-3.5 h-3.5" /> {tf("{jumlah} diterima", { jumlah: receivedCount })}</span>
          <span className="flex items-center gap-1 bg-amber-50 text-amber-700 border border-amber-200 px-2.5 py-1 rounded-full"><Clock className="w-3.5 h-3.5" /> {tf("{jumlah} menunggu", { jumlah: pendingCount })}</span>
        </div>
      </div>

      {/* Notifikasi Request Pembelian dari SPV */}
      {pendingRequests.length > 0 && (
        <div className="bg-amber-50 border border-amber-200 rounded-2xl p-4 shadow-sm">
          <div className="flex items-center gap-2 mb-3">
            <Inbox className="w-5 h-5 text-amber-600" />
            <h3 className="font-bold text-amber-800">
              {pendingRequests.length} Request Pembelian Menunggu Persetujuan
            </h3>
          </div>
          <div className="space-y-2.5">
            {pendingRequests.map((r) => (
              <div key={r.id} className="bg-white border border-amber-200 rounded-xl p-3.5">
                <div className="flex items-center justify-between flex-wrap gap-2">
                  <div>
                    <p className="font-semibold text-slate-800">
                      {r.productName} <span className="text-slate-400 font-normal">× {r.qty}</span>
                    </p>
                    <p className="text-xs text-slate-400 mt-0.5">
                      Diminta oleh {r.requestedBy || "SPV"} · {new Date(r.requestDate + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })}
                    </p>
                  </div>
                  {rejectingId !== r.id && (
                    <div className="flex gap-2">
                      <button
                        onClick={() => handleApprove(r)}
                        className="flex items-center gap-1.5 bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold px-3 py-1.5 rounded-lg"
                      >
                        <CheckCircle2 className="w-3.5 h-3.5" /> Approve
                      </button>
                      <button
                        onClick={() => { setRejectingId(r.id); setRejectReasonText(""); }}
                        className="flex items-center gap-1.5 bg-red-50 hover:bg-red-100 text-red-600 border border-red-200 text-xs font-bold px-3 py-1.5 rounded-lg"
                      >
                        <XCircle className="w-3.5 h-3.5" /> Reject
                      </button>
                    </div>
                  )}
                </div>
                {rejectingId === r.id && (
                  <div className="mt-3 pt-3 border-t border-slate-100">
                    <label className="text-xs font-semibold text-slate-500 mb-1 block">{t("Alasan penolakan (wajib diisi)")}</label>
                    <textarea
                      autoFocus
                      value={rejectReasonText}
                      onChange={(e) => setRejectReasonText(e.target.value)}
                      placeholder={t("cth. Anggaran bulan ini sudah terpakai penuh")}
                      rows={2}
                      className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-red-400"
                    />
                    <div className="flex justify-end gap-2 mt-2">
                      <button onClick={() => { setRejectingId(null); setRejectReasonText(""); }} className="text-xs font-semibold text-slate-500 hover:text-slate-700 px-3 py-1.5">
                        {t("Batal")}

                      </button>
                      <button
                        onClick={() => handleRejectConfirm(r.id)}
                        disabled={!rejectReasonText.trim()}
                        className="bg-red-600 hover:bg-red-500 disabled:bg-slate-300 disabled:cursor-not-allowed text-white text-xs font-bold px-3.5 py-1.5 rounded-lg"
                      >
                        Konfirmasi Tolak
                      </button>
                    </div>
                  </div>
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Quick add form */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
        <p className="text-xs font-semibold text-slate-400 uppercase tracking-wide mb-3">{t("Tambah barang baru")}</p>
        <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-9 gap-3">
          <input type="date" value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500 col-span-2 lg:col-span-1" />
          <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} placeholder={t("Nama barang")} className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500 col-span-2" />
          <input value={form.vendor} onChange={(e) => setForm({ ...form, vendor: e.target.value })} placeholder={t("Nama vendor")} className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500 col-span-2" />
          <input value={form.unit} onChange={(e) => setForm({ ...form, unit: e.target.value })} placeholder={t("Satuan")} className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
          <CurrencyInput value={form.price} onChange={(v) => setForm({ ...form, price: v })} placeholder={t("Harga/pcs")} />
          <input type="number" value={form.qty} onChange={(e) => setForm({ ...form, qty: e.target.value })} placeholder={t("Jumlah")} className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
        </div>
        <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-9 gap-3 mt-3">
          <input value={form.prNo} onChange={(e) => setForm({ ...form, prNo: e.target.value })} placeholder={t("No. PR")} className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
          <input value={form.poNo} onChange={(e) => setForm({ ...form, poNo: e.target.value })} placeholder={t("No. PO")} className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
        </div>
        <div className="flex items-center justify-between flex-wrap gap-2 mt-3">
          <p className="text-sm text-slate-500">{t("Total:")} <span className="font-bold text-slate-800">{idr(total)}</span> <span className="hidden sm:inline text-xs text-slate-400">{t("(No. Receipt bisa diisi belakangan langsung di tabel)")}</span></p>
          <button onClick={addExpense} className="flex items-center gap-1.5 bg-teal-600 hover:bg-teal-500 text-white text-sm font-semibold px-4 py-2 rounded-lg shrink-0">
            <Plus className="w-4 h-4" /> {t("Tambah Barang")}
</button>
        </div>
      </div>

      {/* Pencarian barang — menembus bulan yang tertutup */}
      <div className="bg-white border border-slate-200 rounded-2xl p-3 sm:p-4 shadow-sm">
        <div className="relative">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            value={cari}
            onChange={(e) => setCari(e.target.value)}
            placeholder={t("Cari nama barang, vendor, No. PR / PO / Receipt...")}
            className="w-full border border-slate-200 rounded-lg pl-9 pr-9 py-2.5 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500"
          />
          {cari && (
            <button onClick={() => setCari("")} title={t("Hapus pencarian")}
              className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 p-1">
              <X className="w-4 h-4" />
            </button>
          )}
        </div>
        {kataCari && (
          <p className="text-xs mt-2 text-slate-500">
            {totalHasilCari > 0 ? (
              <>{t("Ditemukan")} <b className="text-slate-700">{totalHasilCari} barang</b> di {groups.length} bulan — bulan yang berisi hasil otomatis dibuka.</>
            ) : (
              <>{t("Tidak ada barang yang cocok dengan \"")}<b className="text-slate-700">{cari}</b>" di tahun {currentYear}.</>
            )}
          </p>
        )}
      </div>

      {/* Sort control */}
      {groups.length > 0 && (
        <div className="flex items-center gap-2 flex-wrap">
          <span className="text-xs font-semibold text-slate-400 uppercase tracking-wide">{t("Urutkan:")}</span>
          {SORT_OPTIONS.map((opt) => (
            <button
              key={opt.id}
              onClick={() => setSortBy(opt.id)}
              className={`text-xs font-semibold px-3 py-1.5 rounded-full border transition-colors ${
                sortBy === opt.id ? "bg-slate-900 text-white border-slate-900" : "bg-white text-slate-500 border-slate-200 hover:border-slate-400"
              }`}
            >
              {t(opt.label)}
            </button>
          ))}
        </div>
      )}

      {/* Grouped-by-month tables */}
      {groups.length === 0 && kataCari && (
        <div className="bg-white border border-slate-200 rounded-2xl py-12 text-center text-slate-400 text-sm">
          {t("Tidak ada barang yang cocok dengan pencarian.")}

        </div>
      )}
      {groups.length === 0 && !kataCari && (
        <div className="bg-white border border-slate-200 rounded-2xl py-14 text-center text-slate-400 text-sm shadow-sm">
          {tf("Belum ada barang yang diinput untuk tahun {tahun}.", { tahun: currentYear })}
        </div>
      )}

      <div className="space-y-4">
        {groups.map((g) => (
          <div key={g.monthIdx} className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
            <button
              onClick={() => toggleMonth(g.monthIdx)}
              className="w-full flex items-center justify-between px-5 py-3.5 bg-slate-50 hover:bg-slate-100 transition-colors"
            >
              <div className="flex items-center gap-2">
                <ChevronDown className={`w-4 h-4 text-slate-400 transition-transform ${isOpen(g.monthIdx) ? "" : "-rotate-90"}`} />
                <span className="font-bold text-slate-800">{g.label} {currentYear}</span>
                <span className="text-xs font-semibold text-slate-400 bg-slate-200/70 px-2 py-0.5 rounded-full">{g.items.length} barang</span>
              </div>
              <span className="text-sm font-bold text-slate-700">Total: {idr(g.total)}</span>
            </button>

            {isOpen(g.monthIdx) && (
              <div className="overflow-x-auto">
                {/* 7 kolom, bukan 13: harga+jumlah, nomor dokumen, dan tanggal terima
                    digabung supaya tabel muat di layar tanpa digeser ke kanan. */}
                <table className="w-full text-sm min-w-[880px]">
                  <thead>
                    <tr className="bg-slate-50/60 text-slate-500 text-xs uppercase tracking-wide border-t border-slate-100">
                      <th className="text-left px-3 py-2.5 font-semibold w-24">{t("Tanggal")}</th>
                      <th className="text-left px-3 py-2.5 font-semibold">{t("Barang & Vendor")}</th>
                      <th className="text-right px-3 py-2.5 font-semibold w-44">{t("Jumlah × Harga")}</th>
                      <th className="text-right px-3 py-2.5 font-semibold w-32">{t("Total")}</th>
                      <th className="text-left px-3 py-2.5 font-semibold w-40">{t("Dokumen")}</th>
                      <th className="text-center px-3 py-2.5 font-semibold w-32">{t("Status")}</th>
                      <th className="w-16"></th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {g.items.map((e) => {
                      const received = !!(e.receiptNo && e.receiptNo.trim() !== "");
                      return (
                        <tr key={e.id} className={received ? "bg-emerald-50/50" : "hover:bg-slate-50/60"}>
                          <td className="px-3 py-2.5 text-slate-600 whitespace-nowrap align-top">
                            {new Date(e.date + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })}
                          </td>
                          <td className="px-3 py-2.5 align-top">
                            <span className={`block font-medium leading-snug ${received ? "text-emerald-700" : "text-slate-800"}`}>{e.name}</span>
                            {e.vendor && <span className="block text-xs text-slate-400 mt-0.5">{e.vendor}</span>}
                          </td>
                          <td className="px-3 py-2.5 text-right text-slate-600 whitespace-nowrap align-top">
                            <span className="font-semibold text-slate-700">{e.qty}</span>
                            <span className="text-slate-400"> {e.unit}</span>
                            <span className="block text-xs text-slate-400">× {idr(e.price)}</span>
                          </td>
                          <td className="px-3 py-2.5 text-right font-semibold text-slate-800 whitespace-nowrap align-top">{idr(e.total)}</td>
                          <td className="px-3 py-2.5 align-top text-xs leading-relaxed">
                            {e.prNo && <span className="block text-slate-500"><span className="text-slate-400">PR</span> {e.prNo}</span>}
                            {e.poNo && <span className="block text-slate-500"><span className="text-slate-400">PO</span> {e.poNo}</span>}
                            {received && <span className="block font-semibold text-emerald-700"><span className="font-normal text-emerald-600/70">RC</span> {e.receiptNo}</span>}
                            {!e.prNo && !e.poNo && !received && <span className="text-slate-300">—</span>}
                          </td>
                          <td className="px-2 py-2.5 text-center align-top">
                            {received ? (
                              <>
                                <span className="inline-flex items-center gap-1 text-emerald-700 bg-emerald-100 text-xs font-bold px-2 py-1 rounded-full"><CheckCircle2 className="w-3.5 h-3.5" /> {t("Diterima")}</span>
                                {e.receiptDate && (
                                  <span className="block text-[11px] text-emerald-700/80 mt-1">
                                    {new Date(e.receiptDate + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })}
                                  </span>
                                )}
                              </>
                            ) : (
                              <span className="inline-flex items-center gap-1 text-amber-700 bg-amber-100 text-xs font-bold px-2 py-1 rounded-full"><Clock className="w-3.5 h-3.5" /> {t("Menunggu")}</span>
                            )}
                          </td>
                          <td className="px-2 py-2.5 align-top">
                            <div className="flex items-center justify-center gap-0.5">
                              <button onClick={() => setEditingItem(e)} title={t("Edit barang")} className="text-slate-400 hover:text-teal-600 hover:bg-teal-50 p-1.5 rounded-md transition-colors">
                                <Pencil className="w-4 h-4" />
                              </button>
                              <button onClick={() => removeExpense(e.id)} title={t("Hapus barang")} className="text-slate-300 hover:text-red-500 hover:bg-red-50 p-1.5 rounded-md transition-colors">
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot>
                    <tr className="bg-slate-50 font-bold text-slate-800">
                      <td colSpan={3} className="px-3 py-2.5 text-right text-xs">SUBTOTAL {g.label.toUpperCase()}</td>
                      <td className="px-3 py-2.5 text-right">{idr(g.total)}</td>
                      <td colSpan={3}></td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            )}
          </div>
        ))}
      </div>

      {groups.length > 0 && (
        <div className="bg-slate-900 text-white rounded-2xl px-5 py-4 flex items-center justify-between">
          <span className="font-semibold text-sm text-slate-300">TOTAL PEMBELIAN BARANG {currentYear}</span>
          <span className="font-bold text-lg">{idr(yearActualTotal)}</span>
        </div>
      )}

      {editingItem && (
        <EditPurchaseModal
          key={editingItem.id}
          item={editingItem}
          onCancel={() => setEditingItem(null)}
          onSave={(draft) => { replaceExpense(editingItem.id, draft); setEditingItem(null); }}
        />
      )}
    </div>
  );
}

// ============================================================
// PERJALANAN DINAS TAB
// ============================================================
function TravelTab({ travelExpenses, travelBudgetTotal, setTravelBudget, travelUsedTotal, travelRemaining, travelPctUsed, addTravelExpense, updateTravelExpense, removeTravelExpense, currentYear }) {
  const { t, tf } = useBahasa();
  const emptyTravelForm = { date: new Date().toISOString().slice(0, 10), person: "", destination: "", purpose: "", amount: "" };
  const [travelForm, setTravelForm] = useState(emptyTravelForm);
  const [editingTravelId, setEditingTravelId] = useState(null);
  const [travelDraft, setTravelDraft] = useState(emptyTravelForm);

  const handleAddTravel = () => {
    const ok = addTravelExpense(travelForm);
    if (ok) setTravelForm({ ...emptyTravelForm, date: travelForm.date });
  };
  const startEditTravel = (t) => {
    setEditingTravelId(t.id);
    setTravelDraft({ date: t.date, person: t.person, destination: t.destination, purpose: t.purpose || "", amount: String(t.amount) });
  };
  const saveEditTravel = () => {
    updateTravelExpense(editingTravelId, travelDraft);
    setEditingTravelId(null);
  };
  const sortedTravel = [...(travelExpenses || [])].sort((a, b) => new Date(b.date) - new Date(a.date));

  return (
    <div className="space-y-5">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div className="flex items-center gap-2.5">
          <span className="w-10 h-10 rounded-xl bg-indigo-100 flex items-center justify-center shrink-0">
            <Plane className="w-5 h-5 text-indigo-600" />
          </span>
          <div>
            <h2 className="font-bold text-slate-800 text-lg">{tf("Perjalanan Dinas {tahun}", { tahun: currentYear })}</h2>
            <p className="text-sm text-slate-400">
              {t("Anggaran setahun & rinciannya. Ikut dihitung di Dashboard, tidak ikut di Forecast.")}

            </p>
          </div>
        </div>
        <span className="flex items-center gap-1 bg-indigo-50 text-indigo-700 border border-indigo-200 text-xs font-semibold px-2.5 py-1 rounded-full shrink-0">
          <Plane className="w-3.5 h-3.5" /> {tf("{jumlah} perjalanan", { jumlah: sortedTravel.length })}
        </span>
      </div>

      {/* Input anggaran dinas setahun */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-sm">
        <p className="text-xs font-semibold text-slate-400 uppercase tracking-wide mb-3">{t("Anggaran Perjalanan Dinas Setahun")}</p>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 items-end">
          <div>
            <label className="block text-[11px] font-semibold text-slate-400 uppercase tracking-wide mb-1.5">{tf("Anggaran {tahun}", { tahun: currentYear })}</label>
            <CurrencyInput value={travelBudgetTotal ? String(travelBudgetTotal) : ""} onChange={(v) => setTravelBudget(v)} placeholder="0" />
          </div>
          <div className="bg-slate-50 border border-slate-200 rounded-xl px-4 py-3">
            <p className="text-[11px] font-semibold text-slate-400 uppercase tracking-wide">{t("Sudah Terpakai")}</p>
            <p className="text-lg font-bold text-slate-800 mt-0.5">{idr(travelUsedTotal)}</p>
          </div>
          <div className={`rounded-xl px-4 py-3 border ${travelRemaining < 0 ? "bg-red-50 border-red-200" : "bg-emerald-50 border-emerald-200"}`}>
            <p className={`text-[11px] font-semibold uppercase tracking-wide ${travelRemaining < 0 ? "text-red-600" : "text-emerald-700"}`}>
              {t(travelRemaining < 0 ? "Melebihi Anggaran" : "Sisa Anggaran")}
            </p>
            <p className={`text-lg font-bold mt-0.5 ${travelRemaining < 0 ? "text-red-700" : "text-emerald-700"}`}>{idr(Math.abs(travelRemaining))}</p>
          </div>
        </div>
        {travelBudgetTotal === 0 ? (
          <p className="text-sm text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 mt-3">
            {tf("⚠️ Anggaran perjalanan dinas {tahun} belum diisi — isi dulu di kolom Anggaran {tahun} di atas supaya sisa anggaran bisa terhitung.", { tahun: currentYear })}
          </p>
        ) : (
          <div className="mt-4">
            <div className="flex items-center justify-between text-xs font-semibold text-slate-500 mb-1.5">
              <span>{t("Pemakaian anggaran")}</span>
              <span className={travelPctUsed >= 100 ? "text-red-600" : travelPctUsed >= 80 ? "text-amber-600" : "text-indigo-600"}>
                {travelPctUsed.toFixed(1)}%
              </span>
            </div>
            <div className="h-2 bg-slate-100 rounded-full overflow-hidden">
              <div
                className={`h-full rounded-full transition-all duration-500 ${travelPctUsed >= 100 ? "bg-red-500" : travelPctUsed >= 80 ? "bg-amber-500" : "bg-indigo-500"}`}
                style={{ width: `${Math.min(100, travelPctUsed)}%` }}
              />
            </div>
            {travelRemaining < 0 && (
              <p className="text-xs font-semibold text-red-600 mt-2">
                Pengeluaran dinas sudah melebihi anggaran sebesar {idr(Math.abs(travelRemaining))}.
              </p>
            )}
          </div>
        )}
        <p className="text-xs text-slate-400 mt-3">
          {t("Angka ini juga bisa diubah dari tab Anggaran. Setiap pengeluaran di bawah otomatis mengurangi sisa anggaran.")}
        </p>
      </div>

      {/* Form tambah perjalanan dinas */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm mb-4">
        <p className="text-xs font-semibold text-slate-400 uppercase tracking-wide mb-3">{t("Catat Perjalanan Dinas Baru")}</p>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
          <input
            type="date"
            value={travelForm.date}
            onChange={(e) => setTravelForm({ ...travelForm, date: e.target.value })}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
          />
          <input
            value={travelForm.person}
            onChange={(e) => setTravelForm({ ...travelForm, person: e.target.value })}
            placeholder={t("Nama pegawai")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
          />
          <input
            value={travelForm.destination}
            onChange={(e) => setTravelForm({ ...travelForm, destination: e.target.value })}
            placeholder={t("Tujuan (kota/lokasi)")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
          />
          <input
            value={travelForm.purpose}
            onChange={(e) => setTravelForm({ ...travelForm, purpose: e.target.value })}
            placeholder={t("Keperluan (opsional)")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
          />
          <CurrencyInput value={travelForm.amount} onChange={(v) => setTravelForm({ ...travelForm, amount: v })} placeholder={t("Biaya")} />
        </div>
        <div className="flex items-center justify-between flex-wrap gap-2 mt-3">
          <p className="text-xs text-slate-400">{tf("Biaya yang dicatat otomatis mengurangi sisa anggaran dinas tahun {tahun}.", { tahun: currentYear })}</p>
          <button onClick={handleAddTravel} className="flex items-center gap-1.5 bg-indigo-600 hover:bg-indigo-500 text-white text-sm font-semibold px-4 py-2 rounded-lg shrink-0">
            <Plus className="w-4 h-4" /> {t("Catat Perjalanan")}
          </button>
        </div>
      </div>

      {/* Riwayat perjalanan dinas */}
      <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
        <div className="px-5 py-3.5 bg-slate-50 border-b border-slate-100">
          <h3 className="font-bold text-slate-800 text-sm">{tf("Riwayat Perjalanan Dinas {tahun}", { tahun: currentYear })}</h3>
        </div>
        {sortedTravel.length === 0 ? (
          <div className="py-12 text-center text-slate-400 text-sm">{t("Belum ada perjalanan dinas dicatat untuk tahun ini.")}</div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-sm min-w-[760px]">
              <thead>
                <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2.5 font-semibold w-28">{t("Tanggal")}</th>
                  <th className="text-left px-3 py-2.5 font-semibold">{t("Nama Pegawai")}</th>
                  <th className="text-left px-3 py-2.5 font-semibold">{t("Tujuan")}</th>
                  <th className="text-left px-3 py-2.5 font-semibold">{t("Keperluan")}</th>
                  <th className="text-right px-3 py-2.5 font-semibold w-36">{t("Biaya")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-24">{t("Aksi")}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {sortedTravel.map((t) => (
                  editingTravelId === t.id ? (
                    <tr key={t.id} className="bg-indigo-50/50">
                      <td className="px-2 py-2">
                        <input type="date" value={travelDraft.date} onChange={(e) => setTravelDraft({ ...travelDraft, date: e.target.value })} className="w-full border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
                      </td>
                      <td className="px-2 py-2">
                        <input value={travelDraft.person} onChange={(e) => setTravelDraft({ ...travelDraft, person: e.target.value })} className="w-full border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
                      </td>
                      <td className="px-2 py-2">
                        <input value={travelDraft.destination} onChange={(e) => setTravelDraft({ ...travelDraft, destination: e.target.value })} className="w-full border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
                      </td>
                      <td className="px-2 py-2">
                        <input value={travelDraft.purpose} onChange={(e) => setTravelDraft({ ...travelDraft, purpose: e.target.value })} className="w-full border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
                      </td>
                      <td className="px-2 py-2">
                        <CurrencyInput compact value={travelDraft.amount} onChange={(v) => setTravelDraft({ ...travelDraft, amount: v })} />
                      </td>
                      <td className="px-2 py-2">
                        <div className="flex items-center justify-center gap-1">
                          <button onClick={saveEditTravel} title={t("Simpan")} className="text-emerald-600 hover:bg-emerald-50 p-1.5 rounded-lg"><CheckCircle2 className="w-4 h-4" /></button>
                          <button onClick={() => setEditingTravelId(null)} title={t("Batal")} className="text-slate-400 hover:bg-slate-100 p-1.5 rounded-lg"><X className="w-4 h-4" /></button>
                        </div>
                      </td>
                    </tr>
                  ) : (
                    <tr key={t.id} className="hover:bg-slate-50/60">
                      <td className="px-3 py-2.5 text-slate-500">
                        {new Date(t.date + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })}
                      </td>
                      <td className="px-3 py-2.5">
                        <span className="inline-flex items-center gap-1.5 font-semibold text-slate-800">
                          <User className="w-3.5 h-3.5 text-slate-400 shrink-0" /> {t.person}
                        </span>
                      </td>
                      <td className="px-3 py-2.5">
                        <span className="inline-flex items-center gap-1.5 text-slate-700">
                          <MapPin className="w-3.5 h-3.5 text-indigo-400 shrink-0" /> {t.destination}
                        </span>
                      </td>
                      <td className="px-3 py-2.5 text-slate-500">{t.purpose || "—"}</td>
                      <td className="px-3 py-2.5 text-right font-bold text-indigo-700">{idr(t.amount)}</td>
                      <td className="px-3 py-2.5">
                        <div className="flex items-center justify-center gap-1">
                          <button onClick={() => startEditTravel(t)} title={t("Edit")} className="text-slate-400 hover:text-teal-600 hover:bg-teal-50 p-1.5 rounded-lg"><Pencil className="w-4 h-4" /></button>
                          <button onClick={() => removeTravelExpense(t.id)} title={t("Hapus")} className="text-slate-300 hover:text-red-500 hover:bg-red-50 p-1.5 rounded-lg"><Trash2 className="w-4 h-4" /></button>
                        </div>
                      </td>
                    </tr>
                  )
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-indigo-50 border-t-2 border-indigo-200">
                  <td colSpan={4} className="px-3 py-3 font-bold text-indigo-900 text-right">TOTAL PERJALANAN DINAS {currentYear}</td>
                  <td className="px-3 py-3 text-right font-bold text-indigo-900">{idr(travelUsedTotal)}</td>
                  <td></td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}

// Panel untuk menyalin link khusus operator. Link-nya memakai hash (#/ambil/...)
// supaya jalan di hosting statis mana pun tanpa pengaturan rewrite tambahan.
function OperatorLinkPanel({ department }) {
  const { t } = useBahasa();
  const [disalin, setDisalin] = useState(false);
  const url = typeof window !== "undefined"
    ? `${window.location.origin}${window.location.pathname}#/ambil/${department}`
    : "";

  const salin = async () => {
    try {
      await navigator.clipboard.writeText(url);
      setDisalin(true);
      setTimeout(() => setDisalin(false), 2000);
    } catch (e) {
      const el = document.getElementById("operator-link-input");
      if (el) { el.select(); document.execCommand("copy"); setDisalin(true); setTimeout(() => setDisalin(false), 2000); }
    }
  };

  return (
    <div className="bg-violet-50 border border-violet-200 rounded-2xl p-4 sm:p-5">
      <div className="flex items-center gap-2 mb-1.5">
        <Send className="w-4 h-4 text-violet-700 shrink-0" />
        <h3 className="font-bold text-violet-900 text-sm">{t("Link Khusus Operator")}</h3>
      </div>
      <p className="text-sm text-slate-600 leading-relaxed">
        {t("Kirim link ini ke operator. Yang terbuka hanya form ambil barang — anggaran, pembelian, dan menu lain tidak kelihatan. Setiap pengambilan langsung mengurangi stok di sini.")}

      </p>
      <div className="flex gap-2 mt-3 flex-wrap">
        <input id="operator-link-input" readOnly value={url}
          onFocus={(e) => e.target.select()}
          className="flex-1 min-w-[220px] border border-violet-200 rounded-lg px-3 py-2 text-xs bg-white text-slate-600 font-mono" />
        <button onClick={salin}
          className="bg-violet-700 hover:bg-violet-600 text-white text-sm font-semibold px-4 py-2 rounded-lg shrink-0">
          {disalin ? "Tersalin ✓" : "Salin Link"}
        </button>
        <a href={url} target="_blank" rel="noreferrer"
          className="bg-white hover:bg-violet-100 text-violet-700 border border-violet-200 text-sm font-semibold px-4 py-2 rounded-lg shrink-0">
          Coba Buka
        </a>
      </div>
      <p className="text-[11px] text-slate-500 mt-2">
        {t("Link ini khusus departemen yang sedang dibuka. Siapa pun yang punya link bisa mencatat pengambilan, jadi bagikan hanya ke operator yang berhak.")}

      </p>
    </div>
  );
}

// ============================================================
// STOK TAB
// ============================================================
const STOCK_STATUS = {
  minus: { label: "Minus — cek data", cls: "bg-red-100 text-red-800 border-red-300", dot: "bg-red-600" },
  habis: { label: "Habis", cls: "bg-red-50 text-red-700 border-red-200", dot: "bg-red-500" },
  order: { label: "Perlu Order", cls: "bg-amber-50 text-amber-700 border-amber-200", dot: "bg-amber-500" },
  aman: { label: "Aman", cls: "bg-emerald-50 text-emerald-700 border-emerald-200", dot: "bg-emerald-500" },
};

function StockTab({
  stockLevels, stockAlerts, stockHistory, awaitingReceiptRows,
  stockStartDate, setStockStartDate, preStartPendingCount,
  addOpnameStock, issueStock, setStockMinimum, setStockPack, removeStockItem, removeStockMovement,
  removeOperatorIssue, goToPurchases, department,
}) {
  const { t, tf } = useBahasa();
  const today = new Date().toISOString().slice(0, 10);
  const [startDraft, setStartDraft] = useState(stockStartDate || today);
  const [editStart, setEditStart] = useState(false);
  const emptyOpname = { date: today, name: "", unit: "pcs", qty: "", party: "", note: "" };
  const [opname, setOpname] = useState(emptyOpname);
  const [showOpname, setShowOpname] = useState(false);
  const emptyIssue = { key: "", qty: "", party: "", note: "", date: today };
  const [issue, setIssue] = useState(emptyIssue);
  const [search, setSearch] = useState("");
  const [histFilter, setHistFilter] = useState("all");
  const [showAllHist, setShowAllHist] = useState(false);
  const [showAwaiting, setShowAwaiting] = useState(false);

  const fmtTgl = (d) =>
    new Date(d + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" });

  const handleOpname = () => {
    const note = opname.note || "Stok awal / opname";
    if (addOpnameStock({ ...opname, note })) setOpname({ ...emptyOpname, date: opname.date, party: opname.party });
  };

  const handleIssue = () => {
    const row = stockLevels.find((r) => r.key === issue.key);
    if (!row) { setIssue({ ...issue }); return; }
    const ok = issueStock({
      name: row.name, unit: row.unit, onHand: row.onHand,
      qty: issue.qty, party: issue.party, note: issue.note, date: issue.date,
    });
    if (ok) setIssue({ ...emptyIssue, date: issue.date, party: issue.party });
  };

  const visibleLevels = stockLevels.filter(
    (r) => !search.trim() || r.name.toLowerCase().includes(search.trim().toLowerCase())
  );

  const histRows = stockHistory.filter((h) => histFilter === "all" || h.type === histFilter);
  const shownHist = showAllHist ? histRows : histRows.slice(0, 25);

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex items-center gap-2.5">
        <span className="w-10 h-10 rounded-xl bg-teal-100 flex items-center justify-center shrink-0">
          <Boxes className="w-5 h-5 text-teal-700" />
        </span>
        <div>
          <h2 className="font-bold text-slate-800 text-lg">{t("Monitoring Stok Barang")}</h2>
          <p className="text-sm text-slate-400">
            {t("Barang masuk otomatis dari No. Receipt di tab Pembelian. Stok berjalan terus lintas tahun.")}

          </p>
        </div>
      </div>

      {/* Link khusus operator */}
      <OperatorLinkPanel department={department} />

      {/* Tanggal mulai pantau stok */}
      {!stockStartDate ? (
        <div className="bg-sky-50 border border-sky-200 rounded-2xl p-4 sm:p-5">
          <h3 className="font-bold text-sky-900 text-sm">{t("Tentukan dulu tanggal mulai stok dipantau")}</h3>
          <p className="text-sm text-slate-600 mt-1.5 leading-relaxed">
            {t("Pembelian lama di sistem ini barangnya sudah terlanjur datang dan sebagian sudah terpakai, tapi pengambilannya tidak pernah tercatat. Kalau semuanya ikut dihitung masuk, sisa stok akan jauh lebih besar daripada kenyataan di gudang.")}
          </p>
          <p className="text-sm text-slate-600 mt-2 leading-relaxed">
            {t("Jadi tentukan satu tanggal sebagai garis mulai. Pembelian sebelum tanggal itu diabaikan, dan stok awalnya Anda isi sekali dari hasil hitung fisik (opname).")}
          </p>
          <div className="flex items-end gap-3 mt-4 flex-wrap">
            <div>
              <label className="block text-[11px] font-semibold text-slate-400 uppercase tracking-wide mb-1.5">{t("Mulai Pantau Stok Dari")}</label>
              <input type="date" value={startDraft} onChange={(e) => setStartDraft(e.target.value)}
                className="border border-slate-200 rounded-lg px-3 py-2 text-sm bg-white focus:outline-none focus:ring-2 focus:ring-sky-500" />
            </div>
            <button onClick={() => setStockStartDate(startDraft)}
              className="bg-sky-700 hover:bg-sky-600 text-white text-sm font-semibold px-4 py-2 rounded-lg">
              {t("Mulai Pantau Stok")}

            </button>
          </div>
        </div>
      ) : (
        <div className="bg-white border border-slate-200 rounded-xl px-4 py-2.5 flex items-center justify-between flex-wrap gap-2">
          <p className="text-xs text-slate-500">
            Stok dipantau sejak <b className="text-slate-700">
              {new Date(stockStartDate + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" })}
            </b>
            {preStartPendingCount > 0 && <> · {preStartPendingCount} pembelian sebelum tanggal ini tidak ikut dihitung</>}
          </p>
          {editStart ? (
            <span className="flex items-center gap-2">
              <input type="date" value={startDraft} onChange={(e) => setStartDraft(e.target.value)}
                className="border border-slate-200 rounded-lg px-2 py-1 text-xs focus:outline-none focus:ring-2 focus:ring-teal-500" />
              <button onClick={() => { setStockStartDate(startDraft); setEditStart(false); }}
                className="text-xs font-semibold text-emerald-700 hover:text-emerald-600">{t("Simpan")}</button>
              <button onClick={() => setEditStart(false)} className="text-xs text-slate-400 hover:text-slate-600">{t("Batal")}</button>
            </span>
          ) : (
            <button onClick={() => { setStartDraft(stockStartDate); setEditStart(true); }}
              className="text-xs font-semibold text-teal-700 hover:text-teal-600 shrink-0">{t("Ubah tanggal")}</button>
          )}
        </div>
      )}

      {/* Ringkasan */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <SummaryCard label={t("Jenis Barang")} value={String(stockLevels.length)} tone="slate" icon={Boxes} />
        <SummaryCard label={t("Stok Aman")} value={String(stockLevels.filter((r) => r.status === "aman").length)} tone="emerald" icon={CheckCircle2} />
        <SummaryCard label={t("Perlu Order")} value={String(stockLevels.filter((r) => r.status === "order").length)} tone="amber" icon={AlertTriangle} />
        <SummaryCard label={t("Habis")} value={String(stockLevels.filter((r) => r.status === "habis" || r.status === "minus").length)} tone="red" icon={XCircle} />
      </div>

      {/* Alert */}
      {stockAlerts.length > 0 && (
        <div className="bg-amber-50 border border-amber-200 rounded-2xl p-4">
          <div className="flex items-center gap-2 mb-3">
            <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0" />
            <h3 className="font-bold text-amber-900 text-sm">{stockAlerts.length} barang perlu segera diorder</h3>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
            {stockAlerts.map((r) => (
              <div key={r.key} className="bg-white border border-amber-200 rounded-xl px-3 py-2.5">
                <p className="font-semibold text-slate-800 text-sm leading-tight">{r.name}</p>
                <p className="text-xs text-slate-500 mt-1">
                  {t("Sisa")}
 <b className={r.onHand <= 0 ? "text-red-600" : "text-amber-700"}>{r.onHand} {r.unit}</b>
                  {r.minStock > 0 && <> · minimum {r.minStock} {r.unit}</>}
                </p>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Posisi stok */}
      <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
        <div className="px-5 py-3.5 bg-slate-50 border-b border-slate-100 flex items-center justify-between flex-wrap gap-2">
          <h3 className="font-bold text-slate-800 text-sm">{t("Posisi Stok")}</h3>
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder={t("Cari barang")}
              className="border border-slate-200 rounded-lg pl-8 pr-3 py-1.5 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
        </div>
        {visibleLevels.length === 0 ? (
          <div className="py-12 text-center text-slate-400 text-sm px-5">
            {stockLevels.length === 0
              ? t("Belum ada barang di stok. Isi stok awal hasil opname di bawah, lalu isi No. Receipt di tab Pembelian setiap barang datang.")
              : "Tidak ada barang yang cocok dengan pencarian."}
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-sm min-w-[1080px]">
              <thead>
                <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2.5 font-semibold">{t("Nama Barang")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-20">{t("Satuan")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-52">{t("Isi per Kemasan")}</th>
                  <th className="text-right px-3 py-2.5 font-semibold w-28">{t("Dari Receipt")}</th>
                  <th className="text-right px-3 py-2.5 font-semibold w-28">{t("Stok Awal")}</th>
                  <th className="text-right px-3 py-2.5 font-semibold w-24">{t("Keluar")}</th>
                  <th className="text-right px-3 py-2.5 font-semibold w-24">{t("Sisa")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-32">{t("Stok Minimum")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-32">{t("Status")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-16">{t("Aksi")}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {visibleLevels.map((r) => {
                  const st = STOCK_STATUS[r.status];
                  return (
                    <tr key={r.key} className="hover:bg-slate-50/60">
                      <td className="px-3 py-2.5 font-semibold text-slate-800">{r.name}</td>
                      <td className="px-3 py-2.5 text-center text-slate-500">{r.unit}</td>
                      <td className="px-2 py-2">
                        <div className="flex items-center justify-center gap-1 text-xs text-slate-500 whitespace-nowrap">
                          <span>1 {r.packUnit} =</span>
                          <input type="number" min="1" value={r.perPack > 1 ? r.perPack : ""}
                            onChange={(e) => setStockPack(r.name, r.unit, { perPack: e.target.value || 1 })}
                            placeholder="1"
                            className="w-14 text-right border border-slate-200 rounded px-1.5 py-1 text-xs focus:outline-none focus:ring-2 focus:ring-teal-500" />
                          <input value={r.unit}
                            onChange={(e) => setStockPack(r.name, r.unit, { unit: e.target.value })}
                            className="w-14 border border-slate-200 rounded px-1.5 py-1 text-xs focus:outline-none focus:ring-2 focus:ring-teal-500" />
                        </div>
                      </td>
                      <td className="px-3 py-2.5 text-right text-emerald-700">{r.fromReceipt}</td>
                      <td className="px-3 py-2.5 text-right text-slate-500">{r.fromOpname}</td>
                      <td className="px-3 py-2.5 text-right text-slate-600">{r.totalOut}</td>
                      <td className={`px-3 py-2.5 text-right font-bold ${r.onHand <= 0 ? "text-red-600" : "text-slate-900"}`}>{r.onHand}</td>
                      <td className="px-2 py-2">
                        <input type="number" min="0" value={r.minStock || ""}
                          onChange={(e) => setStockMinimum(r.name, r.unit, e.target.value)} placeholder="0"
                          className="w-full text-right border border-slate-200 rounded px-2 py-1.5 text-xs focus:outline-none focus:ring-2 focus:ring-teal-500" />
                      </td>
                      <td className="px-3 py-2.5 text-center">
                        <span className={`inline-flex items-center gap-1.5 text-xs font-semibold px-2 py-0.5 rounded-full border ${st.cls}`}>
                          <span className={`w-1.5 h-1.5 rounded-full ${st.dot}`} /> {t(st.label)}
                        </span>
                      </td>
                      <td className="px-3 py-2.5 text-center">
                        <button onClick={() => removeStockItem(r.name)} title={t("Hapus stok awal & pengambilan barang ini")}
                          disabled={r.fromReceipt > 0}
                          className={`p-1.5 rounded-lg ${r.fromReceipt > 0 ? "text-slate-200 cursor-not-allowed" : "text-slate-300 hover:text-red-500 hover:bg-red-50"}`}>
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
        <p className="px-5 py-3 text-xs text-slate-400 border-t border-slate-100">
          {t("Dari Receipt = otomatis dari pembelian yang No. Receipt-nya sudah diisi · Stok Awal = hasil opname yang Anda input di bawah. Isi Stok Minimum supaya barangnya muncul di peringatan Perlu Order.")}
          <br />
          {t("Isi per Kemasan dipakai kalau barang dibeli per kemasan tapi dipakai per satuan kecil — misalnya beli 1 box isi 10 pcs: isi angkanya 10 dan satuannya pcs. Semua angka stok, pengambilan, dan stok minimum memakai satuan kecil itu.")}
        </p>
      </div>

      {/* Belum ada No. Receipt */}
      <div className="bg-white border border-amber-200 rounded-2xl overflow-hidden shadow-sm">
        <button onClick={() => setShowAwaiting((v) => !v)}
          className="w-full px-5 py-3.5 bg-amber-50/60 border-b border-amber-100 flex items-center justify-between gap-3 text-left">
          <span className="flex items-center gap-2">
            <Clock className="w-4 h-4 text-amber-700 shrink-0" />
            <span className="font-bold text-slate-800 text-sm">
              {tf("{jumlah} pembelian belum punya No. Receipt", { jumlah: awaitingReceiptRows.length })}
            </span>
          </span>
          <span className="text-xs font-semibold text-amber-700 shrink-0">{t(showAwaiting ? "Tutup ▲" : "Lihat ▼")}</span>
        </button>
        <div className="px-5 py-3 text-xs text-slate-500 border-b border-slate-100">
          {t("Barang-barang ini belum dihitung masuk stok. Begitu barangnya datang, isi No. Receipt-nya di tab Pembelian — stok akan bertambah otomatis.")}
          <button onClick={goToPurchases} className="ml-1 font-semibold text-teal-700 hover:text-teal-600">{t("Buka tab Pembelian →")}</button>
        </div>
        {showAwaiting && (
          awaitingReceiptRows.length === 0 ? (
            <div className="py-8 text-center text-slate-400 text-sm">{t("Semua pembelian sudah punya No. Receipt.")}</div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-sm min-w-[620px]">
                <thead>
                  <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wide">
                    <th className="text-left px-3 py-2.5 font-semibold w-28">{t("Tgl Beli")}</th>
                    <th className="text-left px-3 py-2.5 font-semibold">{t("Nama Barang")}</th>
                    <th className="text-left px-3 py-2.5 font-semibold">{t("Vendor")}</th>
                    <th className="text-right px-3 py-2.5 font-semibold w-24">{t("Jumlah")}</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {awaitingReceiptRows.map((r) => (
                    <tr key={r.id} className="hover:bg-slate-50/60">
                      <td className="px-3 py-2.5 text-slate-500">{fmtTgl(r.date)}</td>
                      <td className="px-3 py-2.5 font-semibold text-slate-800">{r.name} <span className="text-slate-400 font-normal text-xs">({r.unit})</span></td>
                      <td className="px-3 py-2.5 text-slate-500">{r.vendor || "—"}</td>
                      <td className="px-3 py-2.5 text-right font-bold text-slate-700">{r.qty}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )
        )}
      </div>

      {/* Stok awal / opname */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-sm">
        <button onClick={() => setShowOpname((v) => !v)} className="flex items-center gap-2 text-left">
          <ArrowDownToLine className="w-4 h-4 text-slate-700 shrink-0" />
          <span className="font-bold text-slate-800 text-sm">
            Stok Awal / Penyesuaian Opname {showOpname || stockLevels.length === 0 ? "▲" : "▼"}
          </span>
        </button>
        <p className="text-xs text-slate-400 mt-1.5">
          {t("Dipakai sekali saat mulai (hasil hitung fisik gudang), dan sewaktu-waktu untuk mengoreksi selisih hasil opname. Penerimaan barang harian tidak perlu diinput di sini.")}

        </p>
        {(showOpname || stockLevels.length === 0) && (
          <>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 mt-3">
              <input type="date" value={opname.date} onChange={(e) => setOpname({ ...opname, date: e.target.value })}
                className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
              <input value={opname.name} onChange={(e) => setOpname({ ...opname, name: e.target.value })}
                placeholder={t("Nama barang")} list="stock-item-names"
                className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
              <input value={opname.unit} onChange={(e) => setOpname({ ...opname, unit: e.target.value })} placeholder={t("Satuan")}
                className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
              <input type="number" min="1" value={opname.qty} onChange={(e) => setOpname({ ...opname, qty: e.target.value })} placeholder={t("Jumlah")}
                className="border border-slate-200 rounded-lg px-3 py-2 text-sm text-right focus:outline-none focus:ring-2 focus:ring-teal-500" />
              <input value={opname.party} onChange={(e) => setOpname({ ...opname, party: e.target.value })} placeholder={t("Petugas (opsional)")}
                className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
            </div>
            <div className="flex justify-end mt-3">
              <button onClick={handleOpname}
                className="flex items-center gap-1.5 bg-slate-900 hover:bg-slate-800 text-white text-sm font-semibold px-4 py-2 rounded-lg">
                <Plus className="w-4 h-4" /> Masukkan ke Stok
              </button>
            </div>
          </>
        )}
      </div>

      {/* Ambil barang */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-sm">
        <div className="flex items-center gap-2 mb-3">
          <ArrowUpFromLine className="w-4 h-4 text-slate-700 shrink-0" />
          <h3 className="font-bold text-slate-800 text-sm">{t("Ambil Barang dari Stok")}</h3>
        </div>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
          <input type="date" value={issue.date} onChange={(e) => setIssue({ ...issue, date: e.target.value })}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
          <select value={issue.key} onChange={(e) => setIssue({ ...issue, key: e.target.value })}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm bg-white focus:outline-none focus:ring-2 focus:ring-teal-500">
            <option value="">{t("Pilih barang")}</option>
            {stockLevels.map((r) => (
              <option key={r.key} value={r.key} disabled={r.onHand <= 0}>{r.name} — sisa {r.onHand} {r.unit}</option>
            ))}
          </select>
          <input type="number" min="1" value={issue.qty} onChange={(e) => setIssue({ ...issue, qty: e.target.value })} placeholder={t("Jumlah")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm text-right focus:outline-none focus:ring-2 focus:ring-teal-500" />
          <input value={issue.party} onChange={(e) => setIssue({ ...issue, party: e.target.value })} placeholder={t("Nama pengambil")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
          <input value={issue.note} onChange={(e) => setIssue({ ...issue, note: e.target.value })} placeholder={t("Keperluan (opsional)")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500" />
        </div>
        <div className="flex items-center justify-between flex-wrap gap-2 mt-3">
          <p className="text-xs text-slate-400">{t("Jumlah yang diambil otomatis mengurangi sisa stok.")}</p>
          <button onClick={handleIssue}
            className="flex items-center gap-1.5 bg-slate-900 hover:bg-slate-800 text-white text-sm font-semibold px-4 py-2 rounded-lg shrink-0">
            <Plus className="w-4 h-4" /> Catat Pengambilan
          </button>
        </div>
      </div>

      <datalist id="stock-item-names">
        {stockLevels.map((r) => <option key={r.key} value={r.name} />)}
      </datalist>

      {/* Riwayat */}
      <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
        <div className="px-5 py-3.5 bg-slate-50 border-b border-slate-100 flex items-center justify-between flex-wrap gap-2">
          <h3 className="font-bold text-slate-800 text-sm">{t("Riwayat Keluar Masuk Barang")}</h3>
          <div className="flex gap-1">
            {[["all", t("Semua")], ["in", t("Masuk")], ["out", t("Keluar")]].map(([v, label]) => (
              <button key={v} onClick={() => setHistFilter(v)}
                className={`text-xs font-semibold px-2.5 py-1 rounded-lg border ${
                  histFilter === v ? "bg-slate-900 text-white border-slate-900" : "bg-white text-slate-500 border-slate-200 hover:bg-slate-50"
                }`}>{label}</button>
            ))}
          </div>
        </div>
        {shownHist.length === 0 ? (
          <div className="py-12 text-center text-slate-400 text-sm">{t("Belum ada mutasi barang.")}</div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-sm min-w-[800px]">
              <thead>
                <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2.5 font-semibold w-28">{t("Tanggal")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-32">{t("Jenis")}</th>
                  <th className="text-left px-3 py-2.5 font-semibold">{t("Barang")}</th>
                  <th className="text-right px-3 py-2.5 font-semibold w-24">{t("Jumlah")}</th>
                  <th className="text-left px-3 py-2.5 font-semibold">{t("Vendor / Nama")}</th>
                  <th className="text-left px-3 py-2.5 font-semibold">{t("Keterangan")}</th>
                  <th className="text-center px-3 py-2.5 font-semibold w-16">{t("Aksi")}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {shownHist.map((h) => {
                  const masuk = h.type === "in";
                  const jenis = h.kind === "receipt"
                    ? { label: "Terima (Receipt)", cls: "bg-emerald-50 text-emerald-700 border-emerald-200" }
                    : h.kind === "opname"
                      ? { label: "Stok Awal", cls: "bg-sky-50 text-sky-700 border-sky-200" }
                      : h.kind === "operator"
                        ? { label: "Diambil (Operator)", cls: "bg-violet-50 text-violet-700 border-violet-200" }
                        : { label: "Diambil", cls: "bg-slate-100 text-slate-700 border-slate-200" };
                  return (
                    <tr key={h.id} className="hover:bg-slate-50/60">
                      <td className="px-3 py-2.5 text-slate-500">{fmtTgl(h.date)}</td>
                      <td className="px-3 py-2.5 text-center">
                        <span className={`inline-flex items-center gap-1 text-xs font-semibold px-2 py-0.5 rounded-full border ${jenis.cls}`}>
                          {masuk ? <ArrowDownToLine className="w-3 h-3" /> : <ArrowUpFromLine className="w-3 h-3" />}
                          {jenis.label}
                        </span>
                      </td>
                      <td className="px-3 py-2.5 font-semibold text-slate-800">{h.name}</td>
                      <td className={`px-3 py-2.5 text-right font-bold ${masuk ? "text-emerald-700" : "text-slate-700"}`}>
                        {masuk ? "+" : "−"}{h.qty} {h.unit}
                      </td>
                      <td className="px-3 py-2.5 text-slate-600">{h.party || "—"}</td>
                      <td className="px-3 py-2.5 text-slate-500">{h.note || "—"}</td>
                      <td className="px-3 py-2.5 text-center">
                        {h.kind === "receipt" ? (
                          <span title={t("Dihapus dengan mengosongkan No. Receipt di tab Pembelian")} className="text-slate-200 cursor-not-allowed inline-block p-1.5">
                            <Trash2 className="w-4 h-4" />
                          </span>
                        ) : (
                          <button
                            onClick={() => (h.kind === "operator" ? removeOperatorIssue(h.id) : removeStockMovement(h.id))}
                            title={t("Hapus")}
                            className="text-slate-300 hover:text-red-500 hover:bg-red-50 p-1.5 rounded-lg">
                            <Trash2 className="w-4 h-4" />
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
        {histRows.length > 25 && (
          <div className="px-5 py-3 border-t border-slate-100 text-center">
            <button onClick={() => setShowAllHist((v) => !v)} className="text-xs font-semibold text-teal-700 hover:text-teal-600">
              {showAllHist ? "Tampilkan 25 terakhir saja" : `Tampilkan semua ${histRows.length} mutasi`}
            </button>
          </div>
        )}
      </div>
    </div>
  );
}

// ============================================================
// REQUEST TAB (Request Pembelian oleh SPV)
// ============================================================
function RequestTab({ requests, addRequest, deleteRequest, currentYear }) {
  const { t, tf } = useBahasa();
  const [productName, setProductName] = useState("");
  const [qty, setQty] = useState("");
  const [requestedBy, setRequestedBy] = useState("");
  const [openMonths, setOpenMonths] = useState({});
  const now = new Date();

  const handleSubmit = () => {
    const ok = addRequest(productName, qty, requestedBy);
    if (ok) {
      setProductName("");
      setQty("");
    }
  };

  const statusBadge = {
    pending: { label: "Menunggu", cls: "bg-amber-50 text-amber-700 border-amber-200", icon: Clock },
    approved: { label: "Disetujui", cls: "bg-emerald-50 text-emerald-700 border-emerald-200", icon: CheckCircle2 },
    rejected: { label: "Ditolak", cls: "bg-red-50 text-red-700 border-red-200", icon: XCircle },
  };

  const isPastMonth = (mi) => {
    if (currentYear < now.getFullYear()) return true;
    if (currentYear > now.getFullYear()) return false;
    return mi < now.getMonth();
  };
  const isOpen = (mi) => (openMonths[mi] !== undefined ? openMonths[mi] : !isPastMonth(mi));
  const toggleMonth = (mi) => setOpenMonths((prev) => ({ ...prev, [mi]: !isOpen(mi) }));

  const groups = useMemo(() => {
    const out = [];
    for (let mi = 0; mi < 12; mi++) {
      const items = (requests || [])
        .filter((r) => {
          const d = new Date(r.requestDate + "T00:00:00");
          return !isNaN(d) && d.getMonth() === mi;
        })
        .sort((a, b) => new Date(b.requestDate) - new Date(a.requestDate));
      if (items.length === 0) continue;
      out.push({ monthIdx: mi, label: MONTHS_FULL[mi], items });
    }
    return out;
  }, [requests]);

  return (
    <div className="space-y-4">
      <div>
        <h2 className="font-bold text-slate-800 text-lg">{t("Request Pembelian")}</h2>
        <p className="text-sm text-slate-400">{t("Ajukan permintaan pembelian barang — tim Pembelian akan meninjau dan menyetujui atau menolaknya.")}</p>
      </div>

      {/* Form request baru */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
        <p className="text-xs font-semibold text-slate-400 uppercase tracking-wide mb-3">{t("Ajukan Request Baru")}</p>
        <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
          <input
            value={productName}
            onChange={(e) => setProductName(e.target.value)}
            placeholder={t("Nama produk yang ingin dibeli")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500 md:col-span-2"
          />
          <input
            type="number"
            value={qty}
            onChange={(e) => setQty(e.target.value)}
            placeholder={t("Jumlah")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500"
          />
          <input
            value={requestedBy}
            onChange={(e) => setRequestedBy(e.target.value)}
            placeholder={t("Nama SPV/Pemohon (opsional)")}
            className="border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500"
          />
        </div>
        <div className="flex justify-end mt-3">
          <button onClick={handleSubmit} className="flex items-center gap-1.5 bg-teal-600 hover:bg-teal-500 text-white text-sm font-semibold px-4 py-2 rounded-lg">
            <Send className="w-4 h-4" /> Submit Request
          </button>
        </div>
      </div>

      {/* Riwayat request, dikelompokkan per bulan */}
      {groups.length === 0 && (
        <div className="bg-white border border-slate-200 rounded-2xl py-14 text-center text-slate-400 text-sm shadow-sm">
          {tf("Belum ada request pembelian yang diajukan untuk tahun {tahun}.", { tahun: currentYear })}
        </div>
      )}

      <div className="space-y-4">
        {groups.map((g) => {
          const pendingInMonth = g.items.filter((r) => r.status === "pending").length;
          return (
            <div key={g.monthIdx} className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
              <button
                onClick={() => toggleMonth(g.monthIdx)}
                className="w-full flex items-center justify-between px-5 py-3.5 bg-slate-50 hover:bg-slate-100 transition-colors"
              >
                <div className="flex items-center gap-2">
                  <ChevronDown className={`w-4 h-4 text-slate-400 transition-transform ${isOpen(g.monthIdx) ? "" : "-rotate-90"}`} />
                  <span className="font-bold text-slate-800">{g.label} {currentYear}</span>
                  <span className="text-xs font-semibold text-slate-400 bg-slate-200/70 px-2 py-0.5 rounded-full">{g.items.length} request</span>
                </div>
                {pendingInMonth > 0 && (
                  <span className="text-xs font-bold text-amber-700 bg-amber-100 px-2.5 py-1 rounded-full">{tf("{jumlah} menunggu", { jumlah: pendingInMonth })}</span>
                )}
              </button>

              {isOpen(g.monthIdx) && (
                <div className="divide-y divide-slate-100">
                  {g.items.map((r) => {
                    const badge = statusBadge[r.status] || statusBadge.pending;
                    const BadgeIcon = badge.icon;
                    return (
                      <div key={r.id} className="px-5 py-3.5">
                        <div className="flex items-center justify-between flex-wrap gap-2">
                          <div>
                            <p className="font-semibold text-slate-800">
                              {r.productName} <span className="text-slate-400 font-normal">× {r.qty}</span>
                            </p>
                            <p className="text-xs text-slate-400 mt-0.5">
                              {r.requestedBy ? `Oleh ${r.requestedBy} · ` : ""}
                              Diajukan {new Date(r.requestDate + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })}
                            </p>
                          </div>
                          <div className="flex items-center gap-2">
                            <span className={`inline-flex items-center gap-1 text-xs font-bold px-2.5 py-1 rounded-full border ${badge.cls}`}>
                              <BadgeIcon className="w-3.5 h-3.5" /> {badge.label}
                            </span>
                            {r.status === "pending" && (
                              <button onClick={() => deleteRequest(r.id)} title={t("Batalkan request")} className="text-slate-300 hover:text-red-500 p-1.5">
                                <Trash2 className="w-4 h-4" />
                              </button>
                            )}
                          </div>
                        </div>
                        {r.status === "rejected" && r.rejectReason && (
                          <div className="mt-2 bg-red-50 border border-red-200 rounded-lg px-3 py-2 text-xs text-red-700">
                            <span className="font-bold">{t("Alasan ditolak:")}</span> {r.rejectReason}
                          </div>
                        )}
                        {r.status === "approved" && (
                          <div className="mt-2 bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-2 text-xs text-emerald-700">
                            {t("Disetujui — sudah masuk ke form pembelian di tab Pembelian.")}

                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ============================================================
// FORECAST TAB — rencana pembelian barang otomatis (bukan anggaran)
// ============================================================
function ForecastTab({ expensesByYear, years, addRequest, flashToast, department, settings, setSettings }) {
  const { t } = useBahasa();
  const nowY = new Date().getFullYear();
  const nowM = new Date().getMonth() + 1;
  // Peringatan: bulan berjalan belum ada pembelian tercatat, padahal bulan yang sama
  // tahun lalu ada. Sistem tidak bisa membedakan "memang tidak beli" dari "belum diinput",
  // jadi lebih baik dikasih tahu daripada diam-diam menurunkan angka prediksi.
  const bulanIniKosong = useMemo(() => {
    const punya = (y) => (expensesByYear[y] || []).some((e) => {
      const d = new Date(e.date + "T00:00:00");
      return !isNaN(d) && d.getFullYear() === y && d.getMonth() + 1 === nowM;
    });
    return !punya(nowY) && punya(nowY - 1);
  }, [expensesByYear, nowY, nowM]);
  const historicalYears = years.filter((y) => (expensesByYear[y] || []).length > 0);
  const suggestedTarget = historicalYears.length ? Math.max(...historicalYears) + 1 : new Date().getFullYear() + 1;
  const [targetYear, setTargetYear] = useState(suggestedTarget);
  const [expandedItem, setExpandedItem] = useState(null);
  const [generating, setGenerating] = useState(false);
  const [inflationPct, setInflationPct] = useState(5); // estimasi kenaikan harga per tahun
  // Normalnya bulan berjalan belum dianggap final (pembeliannya masih bisa bertambah).
  // Kalau semua pembelian bulan ini sudah diinput, centang ini untuk memakai angka nyata.
  const [bulanIniSelesai, setBulanIniSelesai] = useState(false);

  const forecast = useMemo(
    () => computeItemForecast(expensesByYear, historicalYears, targetYear, inflationPct, bulanIniSelesai),
    [expensesByYear, historicalYears.join(","), targetYear, inflationPct, bulanIniSelesai]
  );

  const totalEstimatedCost = forecast.reduce((s, f) => s + f.estimatedCost, 0);
  const totalEstimatedCostNoInflation = forecast.reduce((s, f) => s + f.estimatedCostNoInflation, 0);
  const totalItems = forecast.length;

  const trendBadge = {
    up: { label: "Naik", cls: "bg-emerald-50 text-emerald-700 border-emerald-200", icon: TrendingUp },
    down: { label: "Turun", cls: "bg-red-50 text-red-700 border-red-200", icon: TrendingDown },
    stable: { label: "Stabil", cls: "bg-slate-50 text-slate-600 border-slate-200", icon: null },
  };

  // Export Excel forecast dengan RUMUS HIDUP: tiap angka turunan ditulis sebagai formula
  // Excel yang menunjuk ke kolom bahan bakunya, jadi asal-usulnya bisa ditelusuri dan
  // diutak-atik sendiri (misalnya mengubah asumsi kenaikan harga) tanpa membuka aplikasi.
  // Export Excel forecast = 2 sheet:
  //  1) "Usulan Budget <tahun>" — meniru form resmi perusahaan, siap diajukan
  //  2) "Data Perhitungan"      — data mentah + rumus asal-usul tiap angka
  // Sheet form menunjuk ke sheet data, jadi tidak ada angka ketikan yang bisa
  // tertinggal kalau datanya berubah.
  const exportForecastExcel = () => {
    const C = (c) => XLSX.utils.encode_col(c);
    const nowYNow = new Date().getFullYear();
    const tahunUrut = historicalYears.slice().sort((a, b) => a - b);
    const bulanTutupNow = bulanIniSelesai ? new Date().getMonth() + 1 : Math.max(0, new Date().getMonth());
    const namaBulanTutup = bulanTutupNow > 0 ? MONTHS_FULL[bulanTutupNow - 1] : "-";
    const depLabel = DEPARTMENTS.find((d) => d.id === department)?.label || department;

    // ================= SHEET 2: DATA PERHITUNGAN =================
    const kol = [];
    const push = (judul, lebar, jenis) => { kol.push({ judul, lebar, jenis }); return kol.length - 1; };
    const iNama = push("Nama Barang", 30, "teks");
    const iSatuan = push("Satuan", 9, "teks");
    const iVendor = push("Vendor Utama", 18, "teks");
    const iQty = {};
    tahunUrut.forEach((y) => {
      iQty[y] = push(y === nowYNow ? `Qty ${y} (s/d hari ini)` : `Qty ${y} (setahun)`, 18, "angka");
    });
    let iPrevTutup = -1, iNowTutup = -1, iPrevSisa = -1, iNowSisa = -1, iTaksir = -1, iEstimasi = -1;
    const adaBerjalan = tahunUrut.includes(nowYNow) && bulanTutupNow > 0 && bulanTutupNow < 12;
    const labelSisa = bulanTutupNow < 12
      ? (bulanTutupNow === 11 ? MONTHS_FULL[11] : `${MONTHS_FULL[bulanTutupNow]}–${MONTHS_FULL[11]}`)
      : "-";
    if (adaBerjalan) {
      iPrevTutup = push(`Jan–${namaBulanTutup} ${nowYNow - 1}`, 17, "angka");
      iNowTutup = push(`Jan–${namaBulanTutup} ${nowYNow}`, 17, "angka");
      iPrevSisa = push(`${labelSisa} ${nowYNow - 1}`, 15, "angka");
      iNowSisa = push(`${labelSisa} ${nowYNow} (tercatat)`, 18, "angka");
      iTaksir = push(`Taksiran ${labelSisa} ${nowYNow}`, 18, "rumus");
      iEstimasi = push(`Estimasi ${nowYNow} Penuh`, 18, "rumus");
    }
    const iTren = [];
    for (let k = 1; k < tahunUrut.length; k++) {
      iTren.push({ idx: push(`Tren ${tahunUrut[k - 1]}→${tahunUrut[k]}`, 16, "rumus"), dari: tahunUrut[k - 1], ke: tahunUrut[k] });
    }
    const iTrenRata = push("Tren Dipakai", 14, "rumus");
    const iBasis = push("Basis Qty", 12, "rumus");
    const iPrediksi = push(`Prediksi Qty ${targetYear}`, 18, "rumus");
    const iHarga = push("Harga Terakhir", 15, "rupiah");
    const iThHarga = push("Tahun Harga", 12, "angka");
    const iHargaProy = push(`Harga Proyeksi ${targetYear}`, 20, "rumus-rp");
    const iBiaya = push(`Estimasi Biaya ${targetYear}`, 20, "rumus-rp");
    const iBulan = MONTHS.map((m) => push(`Rencana ${m}`, 11, "rumus"));

    const BARIS_HEADER = 7, BARIS_DATA = 8;
    const aoa = [
      [`DATA PERHITUNGAN FORECAST — TAHUN ${targetYear}`],
      [`Departemen ${depLabel} · Riwayat dipakai: ${tahunUrut.join(", ") || "-"}`],
      [],
      ["Kenaikan harga per tahun", inflationPct / 100],
      ["Tahun target", targetYear],
      [`Bulan ${nowYNow} yang dianggap final`, bulanTutupNow],
      [],
      kol.map((k) => k.judul),
    ];
    forecast.forEach(() => aoa.push(kol.map(() => null)));
    const wsData = XLSX.utils.aoa_to_sheet(aoa);

    const setRumus = (ws, r, c, f, v, z) => {
      const ref = XLSX.utils.encode_cell({ r, c });
      ws[ref] = { t: "n", f, v: isFinite(v) ? v : 0 };
      if (z) ws[ref].z = z;
    };
    const setAngka = (ws, r, c, v, z) => {
      const ref = XLSX.utils.encode_cell({ r, c });
      ws[ref] = { t: "n", v: num(v) };
      if (z) ws[ref].z = z;
    };
    const setTeks = (ws, r, c, v, st) => {
      const ref = XLSX.utils.encode_cell({ r, c });
      ws[ref] = { t: "s", v: String(v ?? "") };
      if (st) ws[ref].s = st;
    };

    forecast.forEach((f, i) => {
      const R = BARIS_DATA + i, b = R + 1;
      setTeks(wsData, R, iNama, f.name);
      setTeks(wsData, R, iSatuan, f.unit);
      setTeks(wsData, R, iVendor, f.vendor);
      const perTahun = {};
      (f.qtyPerTahun || []).forEach((x) => { perTahun[x.tahun] = x; });
      tahunUrut.forEach((y) => setAngka(wsData, R, iQty[y], perTahun[y] ? perTahun[y].mentah : 0));
      const selQty = {};
      tahunUrut.forEach((y) => { selQty[y] = `${C(iQty[y])}${b}`; });

      if (adaBerjalan) {
        const rb = f.rincianBerjalan || { prevTutup: 0, aktualTutup: 0, prevSisa: 0, sisaAktual: 0, taksiranSisa: 0 };
        setAngka(wsData, R, iPrevTutup, rb.prevTutup);
        setAngka(wsData, R, iNowTutup, rb.aktualTutup);
        setAngka(wsData, R, iPrevSisa, rb.prevSisa);
        setAngka(wsData, R, iNowSisa, rb.sisaAktual);
        const selPT = `${C(iPrevTutup)}${b}`, selNT = `${C(iNowTutup)}${b}`;
        const selPS = `${C(iPrevSisa)}${b}`, selNS = `${C(iNowSisa)}${b}`;
        setRumus(wsData, R, iTaksir,
          `MAX(0,IF(${selPT}>0,${selPS}*${selNT}/${selPT},${selNT}/$B$6*(12-$B$6)))`, rb.taksiranSisa || 0, "#,##0.0");
        setRumus(wsData, R, iEstimasi, `${selNT}+MAX(${selNS},${C(iTaksir)}${b})`,
          perTahun[nowYNow] ? perTahun[nowYNow].dipakai : 0, "#,##0.0");
        selQty[nowYNow] = `${C(iEstimasi)}${b}`;
      }

      iTren.forEach((t) => {
        const prev = selQty[t.dari], cur = selQty[t.ke];
        const np = perTahun[t.dari] ? perTahun[t.dari].dipakai : 0;
        const nc = perTahun[t.ke] ? perTahun[t.ke].dipakai : 0;
        setRumus(wsData, R, t.idx, `IF(${prev}>0,(${cur}-${prev})/${prev},"")`, np > 0 ? (nc - np) / np : 0, "0.0%");
      });

      if (iTren.length) {
        const daftar = iTren.map((t) => `${C(t.idx)}${b}`).join(",");
        // COUNT mengabaikan sel berisi teks "", yang muncul untuk barang tanpa riwayat
        // tahun sebelumnya. Tanpa penjagaan ini AVERAGE("") menghasilkan #DIV/0!.
        setRumus(wsData, R, iTrenRata, `IF(COUNT(${daftar})=0,0,MAX(-0.5,MIN(1,AVERAGE(${daftar}))))`, f.growthRatePct / 100, "0.0%");
      } else {
        setRumus(wsData, R, iTrenRata, `0`, 0, "0.0%");
      }
      const selTerakhir = selQty[tahunUrut[tahunUrut.length - 1]];
      const semuaSel = tahunUrut.map((y) => selQty[y]).join(",");
      setRumus(wsData, R, iBasis, tahunUrut.length >= 2 ? selTerakhir : `AVERAGE(${semuaSel})`, f.baseQty, "#,##0.0");
      setRumus(wsData, R, iPrediksi, `MAX(0,ROUND(${C(iBasis)}${b}*(1+${C(iTrenRata)}${b}),0))`, f.forecastQty, "#,##0");
      setAngka(wsData, R, iHarga, f.lastPrice, '"Rp" #,##0');
      setAngka(wsData, R, iThHarga, f.lastPriceYear);
      setRumus(wsData, R, iHargaProy, `${C(iHarga)}${b}*POWER(1+$B$4,MAX(0,$B$5-${C(iThHarga)}${b}))`, f.projectedPrice, '"Rp" #,##0');
      setRumus(wsData, R, iBiaya, `${C(iPrediksi)}${b}*${C(iHargaProy)}${b}`, f.estimatedCost, '"Rp" #,##0');
      (f.monthlyForecast || []).forEach((q, m) => setAngka(wsData, R, iBulan[m], q));
    });

    const RT = BARIS_DATA + forecast.length;
    setTeks(wsData, RT, iHargaProy, "TOTAL ESTIMASI");
    setRumus(wsData, RT, iBiaya, `SUM(${C(iBiaya)}${BARIS_DATA + 1}:${C(iBiaya)}${RT})`, totalEstimatedCost, '"Rp" #,##0');

    const RK = RT + 2;
    const ket = [
      "CARA MEMBACA ANGKANYA",
      `1. Qty tiap tahun diambil langsung dari tab Pembelian (jumlah barang, bukan rupiah).`,
      adaBerjalan
        ? `2. Tahun ${nowYNow} belum selesai. Bulan Jan–${namaBulanTutup} dipakai apa adanya. Untuk ${labelSisa}, dipakai MANA YANG LEBIH BESAR antara pembelian yang sudah tercatat dan taksirannya, jadi angka nyata tidak pernah dikalahkan taksiran.`
        : `2. Semua tahun yang dipakai sudah dianggap final 12 bulan.`,
      `3. Tren tiap peralihan tahun = (tahun ini − tahun lalu) ÷ tahun lalu. "Tren Dipakai" adalah rata-ratanya, dibatasi −50% s/d +100%. Barang tanpa riwayat tahun lalu diberi tren 0%.`,
      `4. Prediksi Qty = Basis Qty × (1 + Tren Dipakai), dibulatkan.`,
      `5. Harga Proyeksi = Harga Terakhir × (1 + kenaikan) pangkat selisih tahun. Ubah sel B4 untuk mencoba asumsi lain.`,
      `6. Kolom "Rencana Jan–Des" adalah sebaran prediksi qty per bulan, dipakai blok CALENDERIZED di sheet Usulan Budget.`,
      `Sel berlatar hijau muda adalah RUMUS. Klik selnya untuk melihat asal-usulnya.`,
    ];
    ket.forEach((t, k) => setTeks(wsData, RK + k, 0, t));

    wsData["!cols"] = kol.map((k) => ({ wch: k.lebar }));
    wsData["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: Math.min(kol.length - 1, 10) } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: Math.min(kol.length - 1, 10) } },
      ...ket.map((_, k) => ({ s: { r: RK + k, c: 0 }, e: { r: RK + k, c: Math.min(kol.length - 1, 10) } })),
    ];
    if (wsData["A1"]) wsData["A1"].s = { font: { bold: true, sz: 14 } };
    if (wsData["A2"]) wsData["A2"].s = { font: { sz: 10, color: { rgb: "475569" } } };
    if (wsData["B4"]) wsData["B4"].z = "0.0%";
    ["A4", "A5", "A6"].forEach((r) => { if (wsData[r]) wsData[r].s = { font: { bold: true } }; });
    ["B4", "B5", "B6"].forEach((r) => { if (wsData[r]) wsData[r].s = { font: { bold: true, color: { rgb: "0F766E" } }, fill: { patternType: "solid", fgColor: { rgb: "ECFDF5" } } }; });
    for (let c = 0; c < kol.length; c++) {
      const ref = XLSX.utils.encode_cell({ r: BARIS_HEADER, c });
      if (wsData[ref]) wsData[ref].s = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { patternType: "solid", fgColor: { rgb: "0F766E" } }, alignment: { wrapText: true, vertical: "center", horizontal: "center" } };
    }
    for (let i = 0; i < forecast.length; i++) {
      kol.forEach((k, c) => {
        if (k.jenis !== "rumus" && k.jenis !== "rumus-rp") return;
        const ref = XLSX.utils.encode_cell({ r: BARIS_DATA + i, c });
        if (wsData[ref]) wsData[ref].s = { ...(wsData[ref].s || {}), fill: { patternType: "solid", fgColor: { rgb: "F0FDFA" } } };
      });
    }
    wsData["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: RK + ket.length, c: kol.length - 1 } });

    // ================= SHEET 1: USULAN BUDGET (form resmi) =================
    const SELISIH_FMT = '"Rp" #,##0;[Red]-"Rp" #,##0;0';
    const VERSI_FORM = BRAND.formVersion;
    const SD = "'Data Perhitungan'";
    const F_NO = 0, F_ITEM = 1, F_UNIT = 2, F_HARGA = 3, F_WAKTU = 4, F_TOTAL = 5, F_REF = 6;
    const F_PHARMA = 8, F_SEMI = 9, F_PACK = 10;
    const F_CAL = 12;                 // M..X = Jan..Des
    const F_CALTOT = F_CAL + 12;      // Y
    const F_SELISIH = F_CALTOT + 1;   // Z  (= kolom AY di form resmi)
    const F_DAS = F_CALTOT + 3;       // AB..AE
    const LEBAR = 30;
    const wsForm = XLSX.utils.aoa_to_sheet([[]]);
    const tulisT = (r, c, v, st) => setTeks(wsForm, r, c, v, st);

    tulisT(0, 0, BRAND.companyName, { font: { bold: true, sz: 12 } });
    tulisT(0, 5, BRAND.formCode, { font: { sz: 10 } });
    tulisT(1, 0, settings.kategoriBudget || depLabel, { font: { bold: true } });
    tulisT(2, 0, `Tahun ${targetYear}`, { font: { bold: true } });
    tulisT(3, 0, "RC "); tulisT(3, 1, `: ${settings.rcCode || RC_DEFAULT[department] || ""}`);
    tulisT(4, 0, "MA"); tulisT(4, 1, `: ${settings.maCode || ""}`);
    tulisT(3, F_WAKTU, "Kenaikan harga/th :", { font: { bold: true } });
    setRumus(wsForm, 3, F_TOTAL, `${SD}!$B$4`, inflationPct / 100, "0.0%");
    tulisT(4, F_WAKTU, "Tahun dasar harga :", { font: { bold: true } });
    setRumus(wsForm, 4, F_TOTAL, `${SD}!$B$5`, targetYear, "0");

    const HDR = { font: { bold: true, sz: 10 }, alignment: { wrapText: true, vertical: "center", horizontal: "center" },
                  border: { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } },
                  fill: { patternType: "solid", fgColor: { rgb: "E2E8F0" } } };
    tulisT(6, F_NO, "No", HDR);
    tulisT(6, F_ITEM, "Item", HDR);
    tulisT(6, F_UNIT, "Unit", HDR);
    tulisT(6, F_HARGA, `Harga/Unit ${targetYear}`, HDR);
    tulisT(6, F_WAKTU, "Waktu Pelaksanaan", HDR);
    tulisT(6, F_TOTAL, `Harga Total\n${targetYear}`, HDR);
    tulisT(6, F_REF, "Nomor Referensi Program Kerja", HDR);
    tulisT(6, F_PHARMA, "Pharma", HDR);
    tulisT(6, F_SEMI, "Semisolid", HDR);
    tulisT(6, F_PACK, "Packaging", HDR);
    tulisT(6, F_CAL, `CALENDERIZED ${targetYear}`, HDR);
    MONTHS_FULL.forEach((m, k) => tulisT(7, F_CAL + k, m, HDR));
    tulisT(6, F_CALTOT, "Total", HDR);
    tulisT(6, F_SELISIH, "Selisih\n(harus 0)", HDR);
    tulisT(6, F_DAS, `DASAR FORECAST`, HDR);
    [`Qty ${tahunUrut[0] ?? ""}`, `Estimasi ${nowYNow}`, "Tren", "Baris Data"].forEach((t, k) => tulisT(7, F_DAS + k, t, HDR));

    const BRS = { border: { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } } };
    const barisForm = 8;
    forecast.forEach((f, i) => {
      const R = barisForm + i, b = R + 1;
      const rData = BARIS_DATA + i + 1; // nomor baris 1-based di sheet data
      setAngka(wsForm, R, F_NO, i + 1);
      setTeks(wsForm, R, F_ITEM, f.name, BRS);
      setRumus(wsForm, R, F_UNIT, `${SD}!${C(iPrediksi)}${rData}`, f.forecastQty, "#,##0");
      setRumus(wsForm, R, F_HARGA, `${SD}!${C(iHargaProy)}${rData}`, f.projectedPrice, '"Rp" #,##0');
      const bulanAda = (f.monthlyForecast || []).map((q, m) => (q > 0 ? MONTHS[m] : null)).filter(Boolean);
      setTeks(wsForm, R, F_WAKTU, bulanAda.length === 12 ? "Jan - Des" : bulanAda.join(", "), BRS);
      setRumus(wsForm, R, F_TOTAL, `${C(F_HARGA)}${b}*${C(F_UNIT)}${b}`, f.estimatedCost, '"Rp" #,##0');
      setTeks(wsForm, R, F_REF, "", BRS);
      [F_PHARMA, F_SEMI, F_PACK].forEach((c) => setTeks(wsForm, R, c, "", BRS));
      (f.monthlyForecast || []).forEach((q, m) => {
        setRumus(wsForm, R, F_CAL + m, `${SD}!${C(iBulan[m])}${rData}*$${C(F_HARGA)}${b}`, q * f.projectedPrice, '"Rp" #,##0');
      });
      const qtyBulanTotal = (f.monthlyForecast || []).reduce((s, q) => s + q, 0);
      setRumus(wsForm, R, F_CALTOT, `SUM(${C(F_CAL)}${b}:${C(F_CAL + 11)}${b})`,
        qtyBulanTotal * f.projectedPrice, '"Rp" #,##0');
      setRumus(wsForm, R, F_SELISIH, `${C(F_TOTAL)}${b}-${C(F_CALTOT)}${b}`,
        f.estimatedCost - qtyBulanTotal * f.projectedPrice, SELISIH_FMT);
      setRumus(wsForm, R, F_DAS, `${SD}!${C(iQty[tahunUrut[0]])}${rData}`,
        (f.qtyPerTahun?.[0]?.mentah) || 0, "#,##0");
      setRumus(wsForm, R, F_DAS + 1, adaBerjalan ? `${SD}!${C(iEstimasi)}${rData}` : `${SD}!${C(iQty[tahunUrut[tahunUrut.length - 1]])}${rData}`,
        f.baseQty, "#,##0.0");
      setRumus(wsForm, R, F_DAS + 2, `${SD}!${C(iTrenRata)}${rData}`, f.growthRatePct / 100, "0.0%");
      setTeks(wsForm, R, F_DAS + 3, `baris ${rData}`);
    });

    const RTF = barisForm + forecast.length;
    tulisT(RTF, F_NO, "T O T A L   : ", { font: { bold: true } });
    const TOT = { font: { bold: true }, fill: { patternType: "solid", fgColor: { rgb: "E2E8F0" } },
                  border: { top: { style: "thin" }, bottom: { style: "double" } } };
    const sumKol = (c, v, z) => {
      setRumus(wsForm, RTF, c, `SUM(${C(c)}${barisForm + 1}:${C(c)}${RTF})`, v, z);
      const ref = XLSX.utils.encode_cell({ r: RTF, c });
      if (wsForm[ref]) wsForm[ref].s = { ...TOT };
    };
    sumKol(F_TOTAL, totalEstimatedCost, '"Rp" #,##0');
    // SUM tiap bulan: kebutuhan biaya per bulan tahun depan (= baris 41 pada form resmi)
    const biayaPerBulan = MONTHS.map((_, m) =>
      forecast.reduce((s, f) => s + ((f.monthlyForecast || [])[m] || 0) * f.projectedPrice, 0));
    biayaPerBulan.forEach((v, m) => sumKol(F_CAL + m, v, '"Rp" #,##0'));
    sumKol(F_CALTOT, biayaPerBulan.reduce((s, v) => s + v, 0), '"Rp" #,##0');
    setRumus(wsForm, RTF, F_SELISIH, `${C(F_TOTAL)}${RTF + 1}-${C(F_CALTOT)}${RTF + 1}`,
      totalEstimatedCost - biayaPerBulan.reduce((s, v) => s + v, 0), SELISIH_FMT);
    { const ref = XLSX.utils.encode_cell({ r: RTF, c: F_SELISIH });
      if (wsForm[ref]) wsForm[ref].s = { ...TOT }; }
    tulisT(RTF + 3, 1, "Keterangan :", { font: { bold: true } });
    tulisT(RTF + 4, 1, `Angka pada kolom Unit dan Harga/Unit ditarik otomatis dari sheet "Data Perhitungan" — bukan ketikan.`);
    tulisT(RTF + 5, 1, `Kolom Nomor Referensi Program Kerja serta Pharma / Semisolid / Packaging diisi manual sesuai kebutuhan.`);
    tulisT(RTF + 6, 1, `Harga/Unit = harga terakhir x (1 + Kenaikan harga/th) pangkat selisih tahun. Ubah ${inflationPct}% di sel B4 sheet "Data Perhitungan" maka seluruh kolom harga, Harga Total dan Calenderized ikut berubah.`);
    tulisT(RTF + 7, 1, `Kolom Selisih = Harga Total - Total Calenderized; harus 0 pada setiap baris dan pada baris T O T A L.`);
    tulisT(RTF + 8, 1, `Baris T O T A L pada tiap bulan = kebutuhan biaya bulan tersebut untuk tahun ${targetYear}.`);
    tulisT(RTF + 9, 1, `Kolom I-L (Pharma / Semisolid / Packaging) disembunyikan. Pilih kolom H sampai M lalu Unhide bila diperlukan.`);
    tulisT(RTF + 10, 1, `${BRAND.appName} ${VERSI_FORM} · ${depLabel} · diexport ${new Date().toLocaleString("id-ID")}`,
      { font: { italic: true, sz: 9, color: { rgb: "94A3B8" } } });

    wsForm["!cols"] = [
      { wch: 5.6 }, { wch: 60 }, { wch: 8.4 }, { wch: 18.3 }, { wch: 27.3 }, { wch: 20.6 }, { wch: 12.1 },
      { wch: 1 },
      // Kolom I, J, K (Pharma / Semisolid / Packaging) dan L disembunyikan.
      // Dipakai dua cara sekaligus — penanda hidden DAN lebar nol — supaya tetap
      // tidak tampil walau dibuka di Excel versi lama atau aplikasi lain.
      // Isinya tidak dibuang: pilih kolom H sampai M lalu Unhide, lebarnya diatur ulang.
      ...[9.7, 8, 8.9, 2.9].map(() => ({ wch: 0, wpx: 0, width: 0, customWidth: 1, hidden: true })),
      ...MONTHS.map(() => ({ wch: 13 })), { wch: 16 }, { wch: 14 }, { wch: 2 },
      { wch: 11 }, { wch: 13 }, { wch: 9 }, { wch: 11 },
    ];
    wsForm["!merges"] = [
      ...[F_NO, F_ITEM, F_UNIT, F_HARGA, F_WAKTU, F_TOTAL, F_REF, F_PHARMA, F_SEMI, F_PACK, F_CALTOT, F_SELISIH]
        .map((c) => ({ s: { r: 6, c }, e: { r: 7, c } })),
      { s: { r: 6, c: F_CAL }, e: { r: 6, c: F_CAL + 11 } },
      { s: { r: 6, c: F_DAS }, e: { r: 6, c: F_DAS + 3 } },
      { s: { r: RTF, c: F_NO }, e: { r: RTF, c: F_UNIT } },
    ];
    wsForm["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: RTF + 11, c: F_DAS + 3 } });

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, wsForm, `Usulan Budget ${targetYear}`);
    XLSX.utils.book_append_sheet(wb, wsData, "Data Perhitungan");
    const out = XLSX.write(wb, { type: "array", bookType: "xlsx", cellStyles: true });
    const blob = new Blob([out], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Usulan_Budget_${targetYear}_${department}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    flashToast("Excel forecast berhasil diunduh");
  };

  const generateRequests = () => {
    if (!forecast.length) return;
    setGenerating(true);
    let count = 0;
    forecast.forEach((f) => {
      if (f.forecastQty > 0) {
        addRequest(f.name, f.forecastQty, "Forecast Otomatis");
        count += 1;
      }
    });
    setGenerating(false);
    flashToast(`${count} Request otomatis dibuat dari forecast — cek & setujui di tab Request`);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div>
          <h2 className="font-bold text-slate-800 text-lg">{t("Forecast Rencana Pembelian Barang")}</h2>
          <p className="text-sm text-slate-400">{t("Prediksi otomatis dari pola pembelian tahun-tahun sebelumnya — bukan anggaran, murni rencana barang apa saja yang kemungkinan perlu dibeli. Perjalanan dinas tidak ikut dihitung di sini.")}</p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <div className="flex items-center gap-1.5 bg-white border border-slate-200 rounded-lg px-2.5 py-1.5">
            <label className="text-[11px] sm:text-xs font-semibold text-slate-500 whitespace-nowrap">{t("Kenaikan harga/th")}</label>
            <input
              type="number"
              min={0}
              max={100}
              step={0.5}
              value={inflationPct}
              onChange={(e) => setInflationPct(Math.max(0, Math.min(100, Number(e.target.value) || 0)))}
              className="w-12 text-xs sm:text-sm font-bold text-slate-800 text-right focus:outline-none"
            />
            <span className="text-xs font-bold text-slate-500">%</span>
          </div>
          <div className="relative">
            <select
              value={targetYear}
              onChange={(e) => setTargetYear(parseInt(e.target.value, 10))}
              className="appearance-none bg-white border border-slate-200 text-slate-700 rounded-lg pl-3 sm:pl-4 pr-8 sm:pr-9 py-1.5 sm:py-2 text-xs sm:text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-teal-500 cursor-pointer"
            >
              {[suggestedTarget, suggestedTarget + 1, suggestedTarget + 2].map((y) => (
                <option key={y} value={y}>{y}</option>
              ))}
            </select>
            <ChevronDown className="w-4 h-4 absolute right-2 sm:right-2.5 top-1/2 -translate-y-1/2 pointer-events-none text-slate-400" />
          </div>
          <button onClick={exportForecastExcel} disabled={!forecast.length} className="flex items-center gap-1.5 sm:gap-2 bg-teal-600 hover:bg-teal-500 disabled:opacity-40 text-white text-xs sm:text-sm font-semibold px-2.5 sm:px-4 py-1.5 sm:py-2 rounded-lg shadow-sm">
            <Download className="w-4 h-4 shrink-0" /> <span className="hidden sm:inline">{t("Export Excel")}</span>
          </button>
        </div>
      </div>

      {historicalYears.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-2xl py-14 text-center text-slate-400 text-sm shadow-sm">
          {t("Belum ada riwayat pembelian sama sekali — forecast baru bisa dihitung setelah ada data pembelian minimal 1 tahun.")}

        </div>
      ) : (
        <>
          {historicalYears.length === 1 && (
            <div className="bg-amber-50 border border-amber-200 text-amber-800 rounded-xl px-4 py-3 text-xs">
              ⚠️ Data historis baru ada untuk tahun <b>{historicalYears[0]}</b> saja. Forecast ini masih pakai asumsi sederhana (pola tahun itu diulang). Makin banyak tahun data terkumpul, makin akurat prediksinya.
            </div>
          )}
          {historicalYears.includes(new Date().getFullYear()) && new Date().getMonth() + 1 < 3 && (
            <div className="bg-sky-50 border border-sky-200 text-sky-800 rounded-xl px-4 py-3 text-xs">
              🛡️ Tahun <b>{new Date().getFullYear()}</b> baru berjalan {new Date().getMonth() + 1} bulan, jadi <b>{t("belum ikut dihitung untuk tren")}</b> — data sesedikit itu terlalu rawan meleset kalau diproyeksikan jadi setahun penuh. Forecast di bawah untuk sementara memakai tahun-tahun yang sudah lengkap saja, dan akan otomatis mulai memperhitungkan {new Date().getFullYear()} setelah lewat bulan ke-3.
            </div>
          )}
          {historicalYears.includes(nowY) && nowM >= 3 && (
            <div className="bg-sky-50 border border-sky-200 text-sky-800 rounded-xl px-4 py-3 text-xs">
              ℹ️ Tahun <b>{nowY}</b> {t("masih berjalan. Bulan")} <b>Januari–{MONTHS_FULL[nowM - 2] || "Desember"}</b> dipakai apa adanya;
              bulan {MONTHS_FULL[nowM - 1]} yang sedang berjalan <b>{t("ditaksir dari pola bulan yang sama tahun lalu")}</b>, dan
              taksirannya menyusut sendiri seiring pembelian bulan ini Anda input. Jadi angka di bawah tetap layak dipakai
              kapan pun ditarik, tidak harus menunggu tutup tahun.
            </div>
          )}

          {/* Isian kop form resmi — ikut tercetak di sheet "Usulan Budget" hasil export */}
          <div className="bg-white border border-slate-200 rounded-xl px-4 py-3">
            <p className="text-xs font-semibold text-slate-500 mb-2.5">
              Kop Form Usulan Budget ({BRAND.formCode}) — dipakai di sheet pertama hasil export
            </p>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label className="block text-[11px] font-semibold text-slate-400 uppercase tracking-wide mb-1">{t("Kategori Budget")}</label>
                <input
                  value={settings.kategoriBudget || ""}
                  onChange={(e) => setSettings({ ...settings, kategoriBudget: e.target.value })}
                  placeholder={t("mis. Perlengkapan Pabrik")}
                  className="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-400 uppercase tracking-wide mb-1">RC</label>
                <input
                  value={settings.rcCode || ""}
                  onChange={(e) => setSettings({ ...settings, rcCode: e.target.value })}
                  placeholder={RC_DEFAULT[department] ? `${RC_DEFAULT[department]} (otomatis)` : "mis. 4211"}
                  className="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-400 uppercase tracking-wide mb-1">MA</label>
                <input
                  value={settings.maCode || ""}
                  onChange={(e) => setSettings({ ...settings, maCode: e.target.value })}
                  placeholder={t("mis. 52440003")}
                  className="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500"
                />
              </div>
            </div>
            <p className="text-[11px] text-slate-400 mt-2">
              Cukup diisi sekali — tersimpan per departemen.
              {RC_DEFAULT[department] ? ` RC ${RC_DEFAULT[department]} sudah terpasang otomatis; isi kolom RC hanya kalau mau diganti.` : ""}
            </p>
          </div>

          {historicalYears.includes(nowY) && (
            <label className="flex items-start gap-2.5 bg-white border border-slate-200 rounded-xl px-4 py-3 cursor-pointer hover:border-teal-300">
              <input
                type="checkbox"
                checked={bulanIniSelesai}
                onChange={(e) => setBulanIniSelesai(e.target.checked)}
                className="mt-0.5 w-4 h-4 accent-teal-600 shrink-0"
              />
              <span className="text-sm text-slate-700">
                <b>Pembelian {MONTHS_FULL[nowM - 1]} {nowY} sudah selesai diinput semua</b>
                <span className="block text-xs text-slate-500 mt-0.5">
                  Centang kalau tidak akan ada pembelian {MONTHS_FULL[nowM - 1]} lagi. Angka {MONTHS_FULL[nowM - 1]} akan
                  dipakai apa adanya, bukan ditaksir — hasilnya sama persis dengan menarik forecast awal Januari nanti.
                </span>
              </span>
            </label>
          )}

          {bulanIniKosong && (
            <div className="bg-amber-50 border border-amber-300 rounded-xl px-4 py-3 text-sm text-amber-900">
              ⚠️ Belum ada pembelian <b>{MONTHS_FULL[nowM - 1]} {nowY}</b> yang tercatat, padahal {MONTHS_FULL[nowM - 1]} {nowY - 1} ada.
              Kalau memang sudah ada pembelian bulan ini tapi belum diinput, <b>{t("input dulu di tab Pembelian")}</b> sebelum menarik
              forecast — kalau tidak, prediksi di bawah akan lebih rendah dari seharusnya.
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <SummaryCard label={t("Item Terdeteksi")} value={totalItems} tone="slate" />
            <SummaryCard label={`Estimasi Total Biaya ${targetYear}`} value={idr(totalEstimatedCost)} tone="slate" icon={TrendingUp} />
            <SummaryCard label={t("Tahun Data Historis")} value={historicalYears.join(", ")} tone="slate" />
          </div>

          {totalEstimatedCost > totalEstimatedCostNoInflation && (
            <p className="text-xs text-slate-400 -mt-1">
              Estimasi di atas sudah memperhitungkan kenaikan harga <b>{inflationPct}% per tahun</b>. Kalau harga dianggap tetap (tanpa kenaikan), totalnya {idr(totalEstimatedCostNoInflation)} — jadi <b>{idr(totalEstimatedCost - totalEstimatedCostNoInflation)}</b> di antaranya berasal dari asumsi kenaikan harga.
            </p>
          )}

          <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
            <div className="px-5 py-3.5 bg-slate-50 border-b border-slate-100 flex items-center justify-between flex-wrap gap-2">
              <h3 className="font-bold text-slate-800 text-sm">Prediksi per Barang — {targetYear}</h3>
              <button
                onClick={generateRequests}
                disabled={generating || !forecast.length}
                className="flex items-center gap-1.5 bg-slate-900 hover:bg-slate-700 disabled:opacity-50 text-white text-xs font-semibold px-3 py-1.5 rounded-lg"
              >
                <Send className="w-3.5 h-3.5" /> Buat Request Otomatis dari Forecast Ini
              </button>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm min-w-[900px]">
                <thead>
                  <tr className="bg-slate-50 text-slate-500 text-xs uppercase tracking-wide">
                    <th className="text-left px-3 py-2.5 font-semibold w-10"></th>
                    <th className="text-left px-3 py-2.5 font-semibold">{t("Nama Barang")}</th>
                    <th className="text-left px-3 py-2.5 font-semibold">{t("Vendor Utama")}</th>
                    <th className="text-right px-3 py-2.5 font-semibold">{t("Rata² Qty/Tahun")}</th>
                    <th className="text-center px-3 py-2.5 font-semibold">{t("Tren")}</th>
                    <th className="text-right px-3 py-2.5 font-semibold">{t("Prediksi Qty")}</th>
                    <th className="text-right px-3 py-2.5 font-semibold">{t("Estimasi Biaya")}</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {forecast.map((f, i) => {
                    const badge = trendBadge[f.trend];
                    const TrendIcon = badge.icon;
                    const isOpen = expandedItem === i;
                    return (
                      <React.Fragment key={i}>
                        <tr className="hover:bg-slate-50/60 cursor-pointer" onClick={() => setExpandedItem(isOpen ? null : i)}>
                          <td className="px-3 py-2.5 text-slate-400">
                            <ChevronDown className={`w-4 h-4 transition-transform ${isOpen ? "rotate-180" : ""}`} />
                          </td>
                          <td className="px-3 py-2.5 font-semibold text-slate-800">
                            {f.name} <span className="text-slate-400 font-normal">({f.unit})</span>
                            {f.notPurchasedLastYear && (
                              <span className="ml-2 inline-flex items-center text-[10px] font-bold px-1.5 py-0.5 rounded bg-slate-100 text-slate-500 border border-slate-200 align-middle">
                                tidak dibeli {f.lastUsableYear}
                              </span>
                            )}
                          </td>
                          <td className="px-3 py-2.5 text-slate-500">{f.vendor}</td>
                          <td className="px-3 py-2.5 text-right text-slate-600">{f.avgQtyPerYear}</td>
                          <td className="px-3 py-2.5 text-center">
                            <span className={`inline-flex items-center gap-1 text-xs font-bold px-2 py-1 rounded-full border ${badge.cls}`}>
                              {TrendIcon && <TrendIcon className="w-3.5 h-3.5" />}
                              {badge.label} {f.growthRatePct !== 0 && `${f.growthRatePct >= 0 ? "+" : ""}${f.growthRatePct.toFixed(0)}%`}
                            </span>
                          </td>
                          <td className="px-3 py-2.5 text-right font-bold text-slate-800">{f.forecastQty}</td>
                          <td className="px-3 py-2.5 text-right font-semibold text-teal-700">{idr(f.estimatedCost)}</td>
                        </tr>
                        {isOpen && (
                          <tr className="bg-slate-50/60">
                            <td></td>
                            <td colSpan={6} className="px-3 py-3">
                              <p className="text-xs font-semibold text-slate-400 uppercase tracking-wide mb-2">Prediksi per Bulan {targetYear}</p>
                              <div className="grid grid-cols-4 sm:grid-cols-6 lg:grid-cols-12 gap-2">
                                {MONTHS.map((m, mi) => (
                                  <div key={m} className="bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-center">
                                    <p className="text-[10px] text-slate-400 font-semibold">{m}</p>
                                    <p className="text-sm font-bold text-slate-700">{f.monthlyForecast[mi]}</p>
                                  </div>
                                ))}
                              </div>
                              <p className="text-[11px] text-slate-400 mt-2">
                                Harga terakhir tercatat: <b>{idr(f.lastPrice)}</b>/{f.unit} (tahun {f.lastPriceYear})
                                {f.yearsAhead > 0 && (
                                  <> {t("· diproyeksikan jadi")} <b className="text-slate-600">{idr(Math.round(f.projectedPrice))}</b>/{f.unit} di {f.targetYear} (naik {f.inflationPct}%/tahun selama {f.yearsAhead} tahun)</>
                                )}
                                {" "}· berdasarkan {f.historicalYears} tahun data historis
                              </p>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

// ============================================================
// QUALITY & OPERATIONAL DASHBOARD — bandingkan Pharma vs Kosmetik
// ============================================================
function QualityDashboard({ flashToast }) {
  const { t } = useBahasa();
  const [qualityYear, setQualityYear] = useState(new Date().getFullYear());
  const [availableYears, setAvailableYears] = useState([new Date().getFullYear()]);
  const [loading, setLoading] = useState(true);
  const [pdfLoading, setPdfLoading] = useState(false);
  const [pharmaMetrics, setPharmaMetrics] = useState(null);
  const [kosmetikMetrics, setKosmetikMetrics] = useState(null);

  // Kumpulkan daftar tahun yang tersedia dari kedua departemen
  useEffect(() => {
    (async () => {
      let ys = new Set([new Date().getFullYear()]);
      try {
        const p = await window.storage.get("pharma::years", false);
        if (p && p.value) JSON.parse(p.value).forEach((y) => ys.add(y));
      } catch (e) {}
      try {
        const k = await window.storage.get("kosmetik::years", false);
        if (k && k.value) JSON.parse(k.value).forEach((y) => ys.add(y));
      } catch (e) {}
      setAvailableYears([...ys].sort((a, b) => a - b));
    })();
  }, []);

  // Muat & hitung data kedua departemen setiap kali tahun yang dipilih berubah
  useEffect(() => {
    (async () => {
      setLoading(true);
      try {
        const [pharmaRaw, kosmetikRaw] = await Promise.all([
          loadDeptYearData("pharma", qualityYear),
          loadDeptYearData("kosmetik", qualityYear),
        ]);
        setPharmaMetrics(computeYearMetrics(pharmaRaw.budget, pharmaRaw.expenses, pharmaRaw.netSales, qualityYear, pharmaRaw.travel));
        setKosmetikMetrics(computeYearMetrics(kosmetikRaw.budget, kosmetikRaw.expenses, kosmetikRaw.netSales, qualityYear, kosmetikRaw.travel));
      } finally {
        setLoading(false);
      }
    })();
  }, [qualityYear]);

  const exportQualityExcel = useCallback(() => {
    if (!pharmaMetrics || !kosmetikMetrics) return;
    const wb = XLSX.utils.book_new();
    const today = new Date().toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" });
    const thin = { style: "thin", color: { rgb: "D1D5DB" } };
    const borderAll = { top: thin, bottom: thin, left: thin, right: thin };
    const headerFill = { patternType: "solid", fgColor: { rgb: "0F172A" } };
    const headerFont = { bold: true, color: { rgb: "FFFFFF" } };
    const titleFont = { bold: true, sz: 14, color: { rgb: "0F172A" } };
    const moneyFmt = '"Rp" #,##0';
    const pctFmt = "0.0";

    const combinedRealisasiXl = pharmaMetrics.totalRealisasi + kosmetikMetrics.totalRealisasi;
    const avgPctXl = (pharmaMetrics.pctTerpakaiYTD + kosmetikMetrics.pctTerpakaiYTD) / 2;
    const avgRatioXl = (pharmaMetrics.ratioYTD + kosmetikMetrics.ratioYTD) / 2;
    const avgPenghematanXl = (pharmaMetrics.penghematanYTD + kosmetikMetrics.penghematanYTD) / 2;

    const rows = [
      ["Total Realisasi", pharmaMetrics.totalRealisasi, kosmetikMetrics.totalRealisasi, combinedRealisasiXl, "money"],
      ["% Terpakai YTD (Anggaran vs Realisasi)", pharmaMetrics.pctTerpakaiYTD, kosmetikMetrics.pctTerpakaiYTD, avgPctXl, "pct"],
      ["Rasio Realisasi terhadap Net Sales", pharmaMetrics.ratioYTD, kosmetikMetrics.ratioYTD, avgRatioXl, "pct2"],
      ["Penghematan", pharmaMetrics.penghematanYTD, kosmetikMetrics.penghematanYTD, avgPenghematanXl, "pct"],
    ];
    const aoa = [
      [`RINGKASAN EKSEKUTIF — QUALITY & OPERATIONAL DIV HEAD — ${qualityYear}`],
      [`Dibuat otomatis pada ${today} · s/d ${monthName(pharmaMetrics.effectiveCutoff)} (YTD)`],
      [],
      ["Indikator", "Pharma Non Pharma", "Kosmetik", "Rata-rata Gabungan"],
      ...rows.map((r) => [r[0], r[4] === "money" ? r[1] : Number((r[1] / 100).toFixed(4)), r[4] === "money" ? r[2] : Number((r[2] / 100).toFixed(4)), r[4] === "money" ? r[3] : Number((r[3] / 100).toFixed(4))]),
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 3 } },
    ];
    if (ws["A1"]) ws["A1"].s = { font: titleFont };
    ws["!cols"] = [{ wch: 36 }, { wch: 20 }, { wch: 20 }, { wch: 20 }];
    for (let c = 0; c < 4; c++) {
      const ref = XLSX.utils.encode_cell({ r: 3, c });
      if (ws[ref]) ws[ref].s = { font: headerFont, fill: headerFill, alignment: { horizontal: "center" }, border: borderAll };
    }
    rows.forEach((r, i) => {
      const rr = 4 + i;
      const fmt = r[4] === "money" ? moneyFmt : (r[4] === "pct2" ? "0.00%" : "0.0%");
      for (let c = 0; c < 4; c++) {
        const ref = XLSX.utils.encode_cell({ r: rr, c });
        if (ws[ref]) {
          ws[ref].s = { border: borderAll, alignment: { horizontal: c === 0 ? "left" : "right" }, font: c === 3 ? { bold: true, color: { rgb: "0D9488" } } : undefined };
          if (c > 0) ws[ref].z = fmt;
        }
      }
    });
    XLSX.utils.book_append_sheet(wb, ws, "Ringkasan Eksekutif");
    const out = XLSX.write(wb, { type: "array", bookType: "xlsx", cellStyles: true });
    const blob = new Blob([out], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Ringkasan_Eksekutif_QualityOperational_${qualityYear}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    flashToast("Excel berhasil diunduh");
  }, [pharmaMetrics, kosmetikMetrics, qualityYear, flashToast]);

  const exportQualityPdf = useCallback(() => {
    if (!pharmaMetrics || !kosmetikMetrics) return;
    setPdfLoading(true);
    try {
      const today = new Date().toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" });
      const combinedRealisasiPdf = pharmaMetrics.totalRealisasi + kosmetikMetrics.totalRealisasi;
      const avgPctPdf = (pharmaMetrics.pctTerpakaiYTD + kosmetikMetrics.pctTerpakaiYTD) / 2;
      const avgRatioPdf = (pharmaMetrics.ratioYTD + kosmetikMetrics.ratioYTD) / 2;
      const avgPenghematanPdf = (pharmaMetrics.penghematanYTD + kosmetikMetrics.penghematanYTD) / 2;
      const rows = [
        ["Total Realisasi", idr(pharmaMetrics.totalRealisasi), idr(kosmetikMetrics.totalRealisasi), idr(combinedRealisasiPdf)],
        ["% Terpakai YTD", `${pharmaMetrics.pctTerpakaiYTD.toFixed(1)}%`, `${kosmetikMetrics.pctTerpakaiYTD.toFixed(1)}%`, `${avgPctPdf.toFixed(1)}%`],
        ["Rasio Realisasi terhadap Net Sales", `${pharmaMetrics.ratioYTD.toFixed(2)}%`, `${kosmetikMetrics.ratioYTD.toFixed(2)}%`, `${avgRatioPdf.toFixed(2)}%`],
        ["Penghematan", `${pharmaMetrics.penghematanYTD.toFixed(1)}%`, `${kosmetikMetrics.penghematanYTD.toFixed(1)}%`, `${avgPenghematanPdf.toFixed(1)}%`],
      ];

      const doc = new jsPDF({ unit: "mm", format: "a4" });
      const pageW = doc.internal.pageSize.getWidth();
      const marginX = 14;
      let y = 16;

      doc.setFont("helvetica", "bold");
      doc.setFontSize(15);
      doc.setTextColor(15, 23, 42);
      doc.text("RINGKASAN EKSEKUTIF — QUALITY & OPERATIONAL DIV HEAD", marginX, y);
      y += 5;
      doc.setFont("helvetica", "normal");
      doc.setFontSize(9);
      doc.setTextColor(100, 116, 139);
      doc.text(`Tahun ${qualityYear}  |  s/d ${monthName(pharmaMetrics.effectiveCutoff)} (YTD)  |  Dicetak pada ${today}`, marginX, y);
      y += 8;

      autoTable(doc, {
        startY: y,
        head: [["Indikator", "Pharma Non Pharma", "Kosmetik", "Rata-rata Gabungan"]],
        body: rows,
        styles: { fontSize: 9, cellPadding: 2.5 },
        headStyles: { fillColor: [15, 23, 42], textColor: 255, fontSize: 8.5 },
        columnStyles: { 1: { halign: "right" }, 2: { halign: "right" }, 3: { halign: "right", fontStyle: "bold", textColor: [13, 148, 136] } },
        margin: { left: marginX, right: marginX },
      });

      let cy = doc.lastAutoTable.finalY + 12;
      doc.setFont("helvetica", "bold");
      doc.setFontSize(11);
      doc.setTextColor(15, 23, 42);
      doc.text("Grafik Perbandingan Kinerja", marginX, cy);
      cy += 5;

      // Grafik 1: Anggaran vs Realisasi (grouped bar, lebar penuh)
      const chartW1 = pageW - marginX * 2, chartH1 = 40;
      const drawGroupedBar = (x0, w, h, pA, pB, kA, kB) => {
        const maxV = Math.max(1, pA, pB, kA, kB);
        const groupW = w / 2, barW = (groupW - 16) / 2;
        const bar = (bx, val, rgb) => {
          const bh = Math.max(0.5, (val / maxV) * (h - 8));
          doc.setFillColor(...rgb);
          doc.rect(bx, x0.y + h - 6 - bh, barW, bh, "F");
        };
        bar(x0.x + 6, pA, [203, 213, 225]);
        bar(x0.x + 6 + barW + 2, pB, [13, 148, 136]);
        bar(x0.x + groupW + 6, kA, [203, 213, 225]);
        bar(x0.x + groupW + 6 + barW + 2, kB, [124, 58, 237]);
        doc.setFontSize(7);
        doc.setTextColor(100, 116, 139);
        doc.text("Pharma Non Pharma", x0.x + groupW / 2 + 6, x0.y + h, { align: "center" });
        doc.text("Kosmetik", x0.x + groupW + groupW / 2 + 6, x0.y + h, { align: "center" });
      };
      drawGroupedBar({ x: marginX, y: cy }, chartW1, chartH1, pharmaMetrics.budgetYTD, pharmaMetrics.actualYTD, kosmetikMetrics.budgetYTD, kosmetikMetrics.actualYTD);
      cy += chartH1 + 8;

      // Grafik 2-4: perbandingan 2 batang per metrik, berdampingan
      const drawSingleBarPair = (x0, w, h, label, pVal, kVal, isPct) => {
        doc.setDrawColor(226, 232, 240);
        doc.roundedRect(x0, cy, w, h, 2, 2);
        doc.setFontSize(7.5);
        doc.setFont("helvetica", "bold");
        doc.setTextColor(100, 116, 139);
        doc.text(label.toUpperCase(), x0 + 4, cy + 6);
        const maxV = Math.max(1, Math.abs(pVal), Math.abs(kVal));
        const barW = 12, gap = 10, bx0 = x0 + (w - barW * 2 - gap) / 2;
        const hP = Math.max(1, (Math.abs(pVal) / maxV) * (h - 22));
        const hK = Math.max(1, (Math.abs(kVal) / maxV) * (h - 22));
        doc.setFillColor(13, 148, 136);
        doc.rect(bx0, cy + h - 8 - hP, barW, hP, "F");
        doc.setFillColor(124, 58, 237);
        doc.rect(bx0 + barW + gap, cy + h - 8 - hK, barW, hK, "F");
        doc.setFontSize(7);
        doc.setFont("helvetica", "bold");
        doc.setTextColor(13, 148, 136);
        doc.text(`${pVal.toFixed(1)}%`, bx0 + barW / 2, cy + h - 10 - hP, { align: "center" });
        doc.setTextColor(124, 58, 237);
        doc.text(`${kVal.toFixed(1)}%`, bx0 + barW + gap + barW / 2, cy + h - 10 - hK, { align: "center" });
      };
      const chartW2 = (pageW - marginX * 2 - 8) / 3;
      const chartH2 = 34;
      drawSingleBarPair(marginX, chartW2, chartH2, "% Terpakai YTD", pharmaMetrics.pctTerpakaiYTD, kosmetikMetrics.pctTerpakaiYTD);
      drawSingleBarPair(marginX + chartW2 + 4, chartW2, chartH2, "Rasio Realisasi terhadap Net Sales", pharmaMetrics.ratioYTD, kosmetikMetrics.ratioYTD);
      drawSingleBarPair(marginX + (chartW2 + 4) * 2, chartW2, chartH2, "Penghematan", pharmaMetrics.penghematanYTD, kosmetikMetrics.penghematanYTD);

      doc.save(`Ringkasan_Eksekutif_QualityOperational_${qualityYear}.pdf`);
      flashToast("PDF berhasil diunduh");
    } finally {
      setPdfLoading(false);
    }
  }, [pharmaMetrics, kosmetikMetrics, qualityYear, flashToast]);

  if (loading || !pharmaMetrics || !kosmetikMetrics) {
    return (
      <div className="flex items-center justify-center py-24 text-slate-400">
        <Loader2 className="w-5 h-5 animate-spin mr-2" /> Memuat data Pharma & Kosmetik...
      </div>
    );
  }

  const combinedRealisasi = pharmaMetrics.totalRealisasi + kosmetikMetrics.totalRealisasi;
  const avgPctTerpakaiYTD = (pharmaMetrics.pctTerpakaiYTD + kosmetikMetrics.pctTerpakaiYTD) / 2;
  const avgRatioYTD = (pharmaMetrics.ratioYTD + kosmetikMetrics.ratioYTD) / 2;
  const avgPenghematanYTD = (pharmaMetrics.penghematanYTD + kosmetikMetrics.penghematanYTD) / 2;
  const deptCards = [
    { label: "Pharma Non Pharma", data: pharmaMetrics, color: "teal" },
    { label: "Kosmetik", data: kosmetikMetrics, color: "violet" },
  ];
  const toneMap = {
    teal: { bar: "bg-teal-500", text: "text-teal-700", chip: "bg-teal-50 border-teal-200" },
    violet: { bar: "bg-violet-500", text: "text-violet-700", chip: "bg-violet-50 border-violet-200" },
  };
  const maxRealisasi = Math.max(1, pharmaMetrics.totalRealisasi, kosmetikMetrics.totalRealisasi);

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div>
          <h2 className="font-bold text-slate-800 text-lg">{t("Ringkasan Eksekutif — Quality & Operational Div Head")}</h2>
          <p className="text-sm text-slate-400">Perbandingan Pharma Non Pharma vs Kosmetik, tahun berjalan (YTD s/d {monthName(pharmaMetrics.effectiveCutoff)} — otomatis mengikuti tanggal hari ini)</p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <div className="relative">
            <select
              value={qualityYear}
              onChange={(e) => setQualityYear(parseInt(e.target.value, 10))}
              className="appearance-none bg-white border border-slate-200 text-slate-700 rounded-lg pl-3 sm:pl-4 pr-8 sm:pr-9 py-1.5 sm:py-2 text-xs sm:text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-teal-500 cursor-pointer"
            >
              {availableYears.map((y) => <option key={y} value={y}>{y}</option>)}
            </select>
            <ChevronDown className="w-4 h-4 absolute right-2 sm:right-2.5 top-1/2 -translate-y-1/2 pointer-events-none text-slate-400" />
          </div>
          <button onClick={exportQualityExcel} className="flex items-center gap-1.5 sm:gap-2 bg-teal-600 hover:bg-teal-500 text-white text-xs sm:text-sm font-semibold px-2.5 sm:px-4 py-1.5 sm:py-2 rounded-lg shadow-sm">
            <Download className="w-4 h-4 shrink-0" /> <span className="hidden sm:inline">{t("Export Excel")}</span>
          </button>
          <button onClick={exportQualityPdf} disabled={pdfLoading} className="flex items-center gap-1.5 sm:gap-2 bg-slate-800 hover:bg-slate-700 disabled:opacity-60 text-white text-xs sm:text-sm font-semibold px-2.5 sm:px-4 py-1.5 sm:py-2 rounded-lg shadow-sm">
            {pdfLoading ? <Loader2 className="w-4 h-4 animate-spin shrink-0" /> : <FileText className="w-4 h-4 shrink-0" />}
            <span className="hidden sm:inline">{pdfLoading ? "Menyiapkan..." : "Export PDF"}</span>
          </button>
        </div>
      </div>

      {/* Total realisasi gabungan */}
      <div className="bg-slate-900 text-white rounded-2xl p-5 flex items-center justify-between">
        <div>
          <p className="text-xs uppercase tracking-wide text-slate-400 font-semibold">{t("Total Realisasi Gabungan (Pharma + Kosmetik)")}</p>
          <p className="text-2xl font-bold mt-1">{idr(combinedRealisasi)}</p>
        </div>
        <TrendingUp className="w-8 h-8 text-teal-400" />
      </div>

      {/* Perbandingan Total Realisasi (bar) */}
      <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm">
        <h3 className="font-bold text-slate-800 mb-4">{t("Perbandingan Total Realisasi")}</h3>
        <div className="space-y-3">
          {deptCards.map((d) => (
            <div key={d.label}>
              <div className="flex justify-between text-sm mb-1">
                <span className="font-semibold text-slate-700">{d.label}</span>
                <span className="font-bold text-slate-800">{idr(d.data.totalRealisasi)}</span>
              </div>
              <div className="h-3 bg-slate-100 rounded-full overflow-hidden">
                <div className={`h-full ${toneMap[d.color].bar} rounded-full transition-all duration-500`} style={{ width: `${Math.max(2, (d.data.totalRealisasi / maxRealisasi) * 100)}%` }} />
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* Grafik-grafik kecil — perbandingan KPI finance antar departemen */}
      <div>
        <h3 className="font-bold text-slate-800 mb-3">{t("Grafik Perbandingan Kinerja")}</h3>
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4 mb-4">
          <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
            <p className="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">{t("Anggaran vs Realisasi (YTD)")}</p>
            <div style={{ width: "100%", height: 200 }}>
              <ResponsiveContainer>
                <ComposedChart
                  data={[
                    { name: "Pharma Non Pharma", Anggaran: pharmaMetrics.budgetYTD, Realisasi: pharmaMetrics.actualYTD },
                    { name: "Kosmetik", Anggaran: kosmetikMetrics.budgetYTD, Realisasi: kosmetikMetrics.actualYTD },
                  ]}
                  margin={{ top: 4, right: 8, left: 0, bottom: 0 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11, fill: "#64748B" }} axisLine={{ stroke: "#E2E8F0" }} tickLine={false} />
                  <YAxis tick={{ fontSize: 10, fill: "#94A3B8" }} axisLine={false} tickLine={false} tickFormatter={(v) => (v >= 1000000 ? `${(v / 1000000).toFixed(0)}jt` : v)} />
                  <Tooltip formatter={(v) => idr(v)} contentStyle={{ fontSize: 12, borderRadius: 8 }} />
                  <Legend wrapperStyle={{ fontSize: 11 }} />
                  <Bar name={t("Anggaran")} dataKey="Anggaran" fill="#CBD5E1" radius={[4, 4, 0, 0]} barSize={28} />
                  <Bar name={t("Realisasi")} dataKey="Realisasi" fill="#0D9488" radius={[4, 4, 0, 0]} barSize={28} />
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
            <p className="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">{t("% Terpakai YTD")}</p>
            <div style={{ width: "100%", height: 200 }}>
              <ResponsiveContainer>
                <ComposedChart
                  data={[
                    { name: "Pharma Non Pharma", value: pharmaMetrics.pctTerpakaiYTD },
                    { name: "Kosmetik", value: kosmetikMetrics.pctTerpakaiYTD },
                  ]}
                  margin={{ top: 4, right: 8, left: 0, bottom: 0 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11, fill: "#64748B" }} axisLine={{ stroke: "#E2E8F0" }} tickLine={false} />
                  <YAxis tick={{ fontSize: 10, fill: "#94A3B8" }} axisLine={false} tickLine={false} tickFormatter={(v) => `${v}%`} />
                  <Tooltip formatter={(v) => `${Number(v).toFixed(1)}%`} contentStyle={{ fontSize: 12, borderRadius: 8 }} />
                  <Bar dataKey="value" radius={[4, 4, 0, 0]} barSize={40}>
                    <Cell fill="#0D9488" />
                    <Cell fill="#7C3AED" />
                  </Bar>
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
            <p className="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">{t("Rasio Realisasi terhadap Net Sales")}</p>
            <div style={{ width: "100%", height: 180 }}>
              <ResponsiveContainer>
                <ComposedChart
                  data={[
                    { name: "Pharma Non Pharma", value: pharmaMetrics.ratioYTD },
                    { name: "Kosmetik", value: kosmetikMetrics.ratioYTD },
                  ]}
                  margin={{ top: 4, right: 8, left: 0, bottom: 0 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11, fill: "#64748B" }} axisLine={{ stroke: "#E2E8F0" }} tickLine={false} />
                  <YAxis tick={{ fontSize: 10, fill: "#94A3B8" }} axisLine={false} tickLine={false} tickFormatter={(v) => `${v}%`} />
                  <Tooltip formatter={(v) => `${Number(v).toFixed(2)}%`} contentStyle={{ fontSize: 12, borderRadius: 8 }} />
                  <Bar dataKey="value" radius={[4, 4, 0, 0]} barSize={40}>
                    <Cell fill="#0D9488" />
                    <Cell fill="#7C3AED" />
                  </Bar>
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
            <p className="text-xs font-semibold text-slate-500 uppercase tracking-wide mb-2">{t("Penghematan")}</p>
            <div style={{ width: "100%", height: 180 }}>
              <ResponsiveContainer>
                <ComposedChart
                  data={[
                    { name: "Pharma Non Pharma", value: pharmaMetrics.penghematanYTD },
                    { name: "Kosmetik", value: kosmetikMetrics.penghematanYTD },
                  ]}
                  margin={{ top: 4, right: 8, left: 0, bottom: 0 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 11, fill: "#64748B" }} axisLine={{ stroke: "#E2E8F0" }} tickLine={false} />
                  <YAxis tick={{ fontSize: 10, fill: "#94A3B8" }} axisLine={false} tickLine={false} tickFormatter={(v) => `${v}%`} />
                  <Tooltip formatter={(v) => `${Number(v).toFixed(1)}%`} contentStyle={{ fontSize: 12, borderRadius: 8 }} />
                  <Bar dataKey="value" radius={[4, 4, 0, 0]} barSize={40}>
                    <Cell fill="#0D9488" />
                    <Cell fill="#7C3AED" />
                  </Bar>
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>
      </div>

      {/* Kartu metrik per departemen */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {deptCards.map((d) => (
          <div key={d.label} className={`bg-white border rounded-2xl p-5 shadow-sm ${toneMap[d.color].chip}`}>
            <h3 className={`font-bold mb-4 ${toneMap[d.color].text}`}>{d.label}</h3>
            <div className="space-y-3">
              <div className="flex items-center justify-between">
                <span className="text-sm text-slate-500">{t("Total Realisasi")}</span>
                <span className="font-bold text-slate-800">{idr(d.data.totalRealisasi)}</span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-sm text-slate-500">{t("% Terpakai YTD")}</span>
                <span className="font-bold text-slate-800">{d.data.pctTerpakaiYTD.toFixed(1)}%</span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-sm text-slate-500">{t("Rasio Realisasi terhadap Net Sales")}</span>
                <span className="font-bold text-slate-800">{d.data.ratioYTD.toFixed(2)}%</span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-sm text-slate-500">{t("Penghematan")}</span>
                <span className={`font-bold ${d.data.penghematanYTD >= 0 ? "text-emerald-600" : "text-red-600"}`}>{d.data.penghematanYTD.toFixed(1)}%</span>
              </div>
            </div>
          </div>
        ))}
      </div>

      {/* Rata-rata gabungan kedua departemen */}
      <div className="bg-white border-2 border-teal-200 rounded-2xl p-5 shadow-sm">
        <h3 className="font-bold text-teal-700 mb-1">{t("Rata-rata Gabungan (Pharma Non Pharma + Kosmetik)")}</h3>
        <p className="text-xs text-slate-400 mb-4">{t("Rata-rata sederhana dari kedua departemen — (Pharma + Kosmetik) ÷ 2")}</p>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div className="bg-teal-50 rounded-xl p-4">
            <p className="text-xs text-teal-700 font-semibold uppercase tracking-wide">{t("% Terpakai YTD")}</p>
            <p className="text-2xl font-bold text-teal-800 mt-1">{avgPctTerpakaiYTD.toFixed(1)}%</p>
          </div>
          <div className="bg-teal-50 rounded-xl p-4">
            <p className="text-xs text-teal-700 font-semibold uppercase tracking-wide">{t("Rasio Realisasi terhadap Net Sales")}</p>
            <p className="text-2xl font-bold text-teal-800 mt-1">{avgRatioYTD.toFixed(2)}%</p>
          </div>
          <div className="bg-teal-50 rounded-xl p-4">
            <p className="text-xs text-teal-700 font-semibold uppercase tracking-wide">{t("Penghematan")}</p>
            <p className={`text-2xl font-bold mt-1 ${avgPenghematanYTD >= 0 ? "text-emerald-700" : "text-red-600"}`}>{avgPenghematanYTD.toFixed(1)}%</p>
          </div>
        </div>
      </div>
    </div>
  );
}

function Field({ label, children }) {
  return (
    <div>
      <label className="text-xs font-semibold text-slate-500 mb-1 block">{label}</label>
      {children}
    </div>
  );
}

function EditPurchaseModal({ item, onCancel, onSave }) {
  const { t } = useBahasa();
  const [draft, setDraft] = useState({ ...item });
  const total = num(draft.price) * num(draft.qty);
  const received = !!(draft.receiptNo && draft.receiptNo.trim() !== "");
  const inputCls = "w-full border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-500";

  return (
    <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm flex items-center justify-center z-50 p-4" onClick={onCancel}>
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-lg max-h-[90vh] overflow-y-auto" onClick={(e) => e.stopPropagation()}>
        <div className="px-6 py-4 border-b border-slate-100 flex items-center justify-between sticky top-0 bg-white rounded-t-2xl">
          <div className="flex items-center gap-2">
            <div className="w-8 h-8 rounded-lg bg-teal-50 flex items-center justify-center">
              <Pencil className="w-4 h-4 text-teal-600" />
            </div>
            <h3 className="font-bold text-slate-800">{t("Edit Barang")}</h3>
          </div>
          <button onClick={onCancel} className="text-slate-400 hover:text-slate-600 hover:bg-slate-100 p-1.5 rounded-md">
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <Field label={t("Tanggal")}>
              <input type="date" value={draft.date} onChange={(e) => setDraft({ ...draft, date: e.target.value })} className={inputCls} />
            </Field>
            <Field label={t("Satuan")}>
              <input value={draft.unit} onChange={(e) => setDraft({ ...draft, unit: e.target.value })} placeholder="pcs / roll / box" className={inputCls} />
            </Field>
          </div>

          <Field label={t("Nama Barang")}>
            <input value={draft.name} onChange={(e) => setDraft({ ...draft, name: e.target.value })} className={inputCls} />
          </Field>

          <Field label={t("Nama Vendor")}>
            <input value={draft.vendor || ""} onChange={(e) => setDraft({ ...draft, vendor: e.target.value })} placeholder={t("cth. PT Sumber Jaya")} className={inputCls} />
          </Field>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <Field label={t("Harga per pcs")}>
              <CurrencyInput value={draft.price} onChange={(v) => setDraft({ ...draft, price: v })} />
            </Field>
            <Field label={t("Jumlah")}>
              <input type="number" value={draft.qty} onChange={(e) => setDraft({ ...draft, qty: e.target.value })} className={inputCls + " text-right"} />
            </Field>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <Field label={t("No. PR")}>
              <input value={draft.prNo || ""} onChange={(e) => setDraft({ ...draft, prNo: e.target.value })} placeholder="-" className={inputCls} />
            </Field>
            <Field label={t("No. PO")}>
              <input value={draft.poNo || ""} onChange={(e) => setDraft({ ...draft, poNo: e.target.value })} placeholder="-" className={inputCls} />
            </Field>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <Field label={t("No. Receipt")}>
              <input
                value={draft.receiptNo || ""}
                onChange={(e) => {
                  const val = e.target.value;
                  setDraft((d) => ({
                    ...d,
                    receiptNo: val,
                    receiptDate: val.trim() && !d.receiptDate ? new Date().toISOString().slice(0, 10) : d.receiptDate,
                  }));
                }}
                placeholder={t("Isi kalau barang sudah diterima")}
                className={`${inputCls} font-semibold ${received ? "border-emerald-300 text-emerald-700 bg-emerald-50" : ""}`}
              />
            </Field>
            <Field label={t("Tanggal Diterima")}>
              <div className="flex gap-1.5">
                <input
                  type="date"
                  value={draft.receiptDate || ""}
                  onChange={(e) => setDraft({ ...draft, receiptDate: e.target.value })}
                  className={`${inputCls} ${received ? "border-emerald-300 text-emerald-700 bg-emerald-50" : ""}`}
                />
                <button
                  type="button"
                  onClick={() => setDraft({ ...draft, receiptDate: new Date().toISOString().slice(0, 10) })}
                  title={t("Isi tanggal hari ini")}
                  className="shrink-0 px-2.5 rounded-lg border border-slate-200 text-xs font-semibold text-slate-500 hover:bg-slate-50"
                >
                  Hari ini
                </button>
              </div>
            </Field>
          </div>

          <div className={`rounded-xl px-4 py-3 flex items-center justify-between ${received ? "bg-emerald-50" : "bg-amber-50"}`}>
            <span className={`text-xs font-bold flex items-center gap-1.5 ${received ? "text-emerald-700" : "text-amber-700"}`}>
              {received ? <CheckCircle2 className="w-4 h-4" /> : <Clock className="w-4 h-4" />}
              {received ? `Barang sudah diterima${draft.receiptDate ? ` pada ${new Date(draft.receiptDate + "T00:00:00").toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })}` : ""}` : "Barang belum diterima"}
            </span>
            <span className="text-sm font-bold text-slate-800">Total: {idr(total)}</span>
          </div>
        </div>

        <div className="px-6 py-4 border-t border-slate-100 flex justify-end gap-2 sticky bottom-0 bg-white rounded-b-2xl">
          <button onClick={onCancel} className="px-4 py-2 text-sm font-semibold text-slate-500 hover:text-slate-700">{t("Batal")}</button>
          <button
            onClick={() => onSave(draft)}
            disabled={!draft.date || !draft.name || !draft.qty}
            className="px-5 py-2 bg-teal-600 hover:bg-teal-500 disabled:bg-slate-300 disabled:cursor-not-allowed text-white text-sm font-bold rounded-lg"
          >
            {t("Simpan Perubahan")}

          </button>
        </div>
      </div>
    </div>
  );
}
