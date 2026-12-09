import React, { useState } from "react";
import { resetDemo } from "../storage/demoAdapter";
import { useBahasa } from "../i18n";

/**
 * Keterangan kecil di pojok layar: memberi tahu pengunjung bahwa isinya data
 * contoh, dan menyediakan tombol untuk mengembalikannya seperti semula.
 * Sengaja ditulis terpisah supaya BudgetTracker.jsx tetap sama persis dengan
 * versi yang dipakai sungguhan.
 */
export default function DemoBanner() {
  const { lang } = useBahasa();
  const en = lang === "en";
  const [sibuk, setSibuk] = useState(false);
  const [tampil, setTampil] = useState(true);
  if (!tampil) return null;

  return (
    <div className="fixed bottom-3 right-3 z-50 max-w-[19rem] rounded-xl bg-slate-900/95 text-slate-100 shadow-xl ring-1 ring-white/10 backdrop-blur px-3.5 py-3 text-[11px] leading-relaxed">
      <div className="flex items-start gap-2">
        <span className="mt-0.5 inline-block rounded bg-teal-500/20 px-1.5 py-0.5 text-[9px] font-bold uppercase tracking-wider text-teal-300">
          Demo
        </span>
        <div className="flex-1">
          <p className="text-slate-300">
            {en
              ? "Everything here is sample data. Change anything you like — it stays in this browser and is never sent anywhere."
              : "Seluruh isinya data contoh. Silakan ubah apa saja — tersimpan di browser ini saja, tidak terkirim ke mana pun."}
          </p>
          <div className="mt-2 flex items-center gap-3">
            <button
              onClick={() => {
                setSibuk(true);
                resetDemo();
                location.reload();
              }}
              disabled={sibuk}
              className="rounded-md bg-teal-500 px-2.5 py-1 text-[11px] font-semibold text-slate-900 hover:bg-teal-400 disabled:opacity-60"
            >
              {sibuk ? (en ? "Loading..." : "Memuat...") : en ? "Reload sample data" : "Muat ulang data contoh"}
            </button>
            <button
              onClick={() => setTampil(false)}
              className="text-slate-400 hover:text-slate-200"
            >
              {en ? "Close" : "Tutup"}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
