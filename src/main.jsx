import React from "react";
import ReactDOM from "react-dom/client";
import BudgetTracker from "./BudgetTracker.jsx";
import { PenyediaBahasa } from "./i18n";
import { installStorage } from "./storage/contract";
import { PAGE_TITLE } from "./brand";
import { demoAdapter, resetDemo } from "./storage/demoAdapter";
import DemoBanner from "./demo/DemoBanner.jsx";
import "./index.css";

// Penyimpanan harus terpasang SEBELUM aplikasi di-render, karena BudgetTracker
// memanggil window.storage di useEffect pertamanya.
//
// Demo build: data contoh terisi otomatis pada kunjungan pertama dan tersimpan
// di browser pengunjung saja. Untuk pemakaian sungguhan, ganti satu baris di
// bawah dengan adapter backend pilihan. Kontraknya: src/storage/contract.js
installStorage(demoAdapter);

// Dipakai tombol "Muat ulang data contoh" di pojok layar.
window.__resetDemo = resetDemo;

// Judul tab mengikuti identitas di brand.js.
document.title = PAGE_TITLE;

ReactDOM.createRoot(document.getElementById("root")).render(
  <React.StrictMode>
    <PenyediaBahasa>
      <BudgetTracker />
      <DemoBanner />
    </PenyediaBahasa>
  </React.StrictMode>
);
