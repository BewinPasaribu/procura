import { Factory, Package, LayoutDashboard } from "lucide-react";

/**
 * =============================================================================
 *  APPLICATION IDENTITY — DEMO BUILD
 * =============================================================================
 * Everything identifying "who this app belongs to" lives in this one file, so
 * the application code never needs to know a company name, a logo, or a form
 * code. Rebranding the app means editing this file and nothing else.
 *
 * This is the public demo identity. Names, departments, and the budget form
 * header below are generic on purpose — the demo ships with invented data.
 *
 * Do NOT change the department `id` values. They are used as the prefix of
 * every storage key ("pharma::budget-2026") and in a few internal checks, so
 * changing them breaks data already saved. What the user sees is `label`,
 * and that is free to change.
 * =============================================================================
 */

export const BRAND = {
  appName: "PROCURA",
  appLongName: "Production Budget & Procurement System",
  primaryColor: "#0D9488",

  // Header of the "Budget Proposal" sheet in the Excel export.
  companyName: "PRODUCTION DIVISION",
  formCode: "FORM-BP-01",

  // Version marker printed in the export, to tell which build a file came from.
  formVersion: "demo v1",

  signers: {
    dibuat: "Admin Staff",
    diketahui: "Section Head",
    disetujui: "Division Head",
  },

  departments: [
    {
      id: "pharma",
      label: "Manufacturing",
      labelEn: "Manufacturing",
      desc: "Anggaran, pembelian, dan request untuk bagian Manufacturing.",
      descEn: "Budget, purchasing, and requests for Manufacturing.",
      icon: Factory,
      color: "teal",
      rc: "4211",
    },
    {
      id: "kosmetik",
      label: "Packaging",
      labelEn: "Packaging",
      desc: "Anggaran, pembelian, dan request untuk bagian Packaging.",
      descEn: "Budget, purchasing, and requests for Packaging.",
      icon: Package,
      color: "violet",
      rc: "4212",
    },
    {
      id: "quality",
      label: "Division Overview",
      labelEn: "Division Overview",
      desc: "Ringkasan & perbandingan kinerja kedua bagian.",
      descEn: "Combined overview and comparison of both areas.",
      icon: LayoutDashboard,
      color: "amber",
      rc: "",
    },
  ],

  logo:
    "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA2NCA2NCI+CjxyZWN0IHdpZHRoPSI2NCIgaGVpZ2h0PSI2NCIgcng9IjE1IiBmaWxsPSIjMEQ5NDg4Ii8+CjxyZWN0IHg9IjE1IiB5PSIzMSIgd2lkdGg9IjciIGhlaWdodD0iMTgiIHJ4PSIyLjIiIGZpbGw9IiM5OUY2RTQiLz4KPHJlY3QgeD0iMjguNSIgeT0iMjMiIHdpZHRoPSI3IiBoZWlnaHQ9IjI2IiByeD0iMi4yIiBmaWxsPSIjQ0NGQkYxIi8+CjxyZWN0IHg9IjQyIiB5PSIxNSIgd2lkdGg9IjciIGhlaWdodD0iMzQiIHJ4PSIyLjIiIGZpbGw9IiNGRkZGRkYiLz4KPHBhdGggZD0iTTE3IDI0LjVsOC41IC04IDcgNi41IDEyLjUgLTEyLjUiIGZpbGw9Im5vbmUiIHN0cm9rZT0iI0ZGRkZGRiIgc3Ryb2tlLXdpZHRoPSIzLjQiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIgb3BhY2l0eT0iMC45MiIvPgo8L3N2Zz4=",
  background:
    "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyMDAgMjAwIj4KPGcgZmlsbD0ibm9uZSIgc3Ryb2tlPSIjMEQ5NDg4IiBzdHJva2Utd2lkdGg9IjIuMiIgc3Ryb2tlLWxpbmVjYXA9InJvdW5kIj4KPHJlY3QgeD0iMjgiIHk9Ijk2IiB3aWR0aD0iMzgiIGhlaWdodD0iMzAiIHJ4PSI0Ii8+CjxyZWN0IHg9IjgxIiB5PSI3OCIgd2lkdGg9IjM4IiBoZWlnaHQ9IjQ4IiByeD0iNCIvPgo8cmVjdCB4PSIxMzQiIHk9IjU4IiB3aWR0aD0iMzgiIGhlaWdodD0iNjgiIHJ4PSI0Ii8+CjxwYXRoIGQ9Ik0yOCAxMjZoMTQ0Ii8+CjxwYXRoIGQ9Ik00MCA4MGwyNCAtMjIgMjIgMTYgMzQgLTM0Ii8+CjxjaXJjbGUgY3g9IjQwIiBjeT0iODAiIHI9IjQuNSIvPjxjaXJjbGUgY3g9IjY0IiBjeT0iNTgiIHI9IjQuNSIvPgo8Y2lyY2xlIGN4PSI4NiIgY3k9Ijc0IiByPSI0LjUiLz48Y2lyY2xlIGN4PSIxMjAiIGN5PSI0MCIgcj0iNC41Ii8+CjwvZz48L3N2Zz4=",
};

export const PAGE_TITLE = `${BRAND.appName} \u2014 ${BRAND.appLongName}`;
