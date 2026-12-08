import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

export default defineConfig({
  // Jalur aset dibuat relatif supaya aplikasi jalan di mana pun ia diletakkan:
  // di akar domain, maupun di sub-folder seperti /procura pada GitHub Pages.
  base: "./",
  plugins: [react()],
  server: {
    port: 5173,
  },
});
