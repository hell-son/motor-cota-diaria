import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { VitePWA } from "vite-plugin-pwa";

export default defineConfig({
  base: "./",
  plugins: [
    react(),
    VitePWA({
      // registra o service worker sozinho e atualiza sem precisar reinstalar o app
      registerType: "autoUpdate",
      // deixa funcionar já no "npm run dev", não só no build de produção
      devOptions: { enabled: true },
      manifest: {
        name: "Motor de Cota Diária — Pandora",
        short_name: "Cota Diária",
        description: "Cálculo de prêmio de produção por cota diária — Projeto Pandora / RT Agrícola",
        start_url: "./",
        display: "standalone",
        background_color: "#1B1611",
        theme_color: "#1B1611",
        icons: [
          { src: "icons/icon-192.png", sizes: "192x192", type: "image/png" },
          { src: "icons/icon-512.png", sizes: "512x512", type: "image/png" },
          { src: "icons/icon-maskable-192.png", sizes: "192x192", type: "image/png", purpose: "maskable" },
          { src: "icons/icon-maskable-512.png", sizes: "512x512", type: "image/png", purpose: "maskable" },
        ],
      },
    }),
  ],
});
