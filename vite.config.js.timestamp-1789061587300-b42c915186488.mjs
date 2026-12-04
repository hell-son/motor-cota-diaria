// vite.config.js
import { defineConfig } from "file:///C:/Users/ROJERRY/Documents/motor-cota-diaria/motor-cota-diaria/node_modules/vite/dist/node/index.js";
import react from "file:///C:/Users/ROJERRY/Documents/motor-cota-diaria/motor-cota-diaria/node_modules/@vitejs/plugin-react/dist/index.js";
import { VitePWA } from "file:///C:/Users/ROJERRY/Documents/motor-cota-diaria/motor-cota-diaria/node_modules/vite-plugin-pwa/dist/index.js";
var vite_config_default = defineConfig({
  base: "./",
  plugins: [
    react(),
    VitePWA({
      // registra o service worker sozinho e atualiza sem precisar reinstalar o app
      registerType: "autoUpdate",
      // deixa funcionar já no "npm run dev", não só no build de produção
      devOptions: { enabled: true },
      manifest: {
        name: "Motor de Cota Di\xE1ria \u2014 Pandora",
        short_name: "Cota Di\xE1ria",
        description: "C\xE1lculo de pr\xEAmio de produ\xE7\xE3o por cota di\xE1ria \u2014 Projeto Pandora / RT Agr\xEDcola",
        start_url: "./",
        display: "standalone",
        background_color: "#1B1611",
        theme_color: "#1B1611",
        icons: [
          { src: "icons/icon-192.png", sizes: "192x192", type: "image/png" },
          { src: "icons/icon-512.png", sizes: "512x512", type: "image/png" },
          { src: "icons/icon-maskable-192.png", sizes: "192x192", type: "image/png", purpose: "maskable" },
          { src: "icons/icon-maskable-512.png", sizes: "512x512", type: "image/png", purpose: "maskable" }
        ]
      }
    })
  ]
});
export {
  vite_config_default as default
};
//# sourceMappingURL=data:application/json;base64,ewogICJ2ZXJzaW9uIjogMywKICAic291cmNlcyI6IFsidml0ZS5jb25maWcuanMiXSwKICAic291cmNlc0NvbnRlbnQiOiBbImNvbnN0IF9fdml0ZV9pbmplY3RlZF9vcmlnaW5hbF9kaXJuYW1lID0gXCJDOlxcXFxVc2Vyc1xcXFxST0pFUlJZXFxcXERvY3VtZW50c1xcXFxtb3Rvci1jb3RhLWRpYXJpYVxcXFxtb3Rvci1jb3RhLWRpYXJpYVwiO2NvbnN0IF9fdml0ZV9pbmplY3RlZF9vcmlnaW5hbF9maWxlbmFtZSA9IFwiQzpcXFxcVXNlcnNcXFxcUk9KRVJSWVxcXFxEb2N1bWVudHNcXFxcbW90b3ItY290YS1kaWFyaWFcXFxcbW90b3ItY290YS1kaWFyaWFcXFxcdml0ZS5jb25maWcuanNcIjtjb25zdCBfX3ZpdGVfaW5qZWN0ZWRfb3JpZ2luYWxfaW1wb3J0X21ldGFfdXJsID0gXCJmaWxlOi8vL0M6L1VzZXJzL1JPSkVSUlkvRG9jdW1lbnRzL21vdG9yLWNvdGEtZGlhcmlhL21vdG9yLWNvdGEtZGlhcmlhL3ZpdGUuY29uZmlnLmpzXCI7aW1wb3J0IHsgZGVmaW5lQ29uZmlnIH0gZnJvbSBcInZpdGVcIjtcbmltcG9ydCByZWFjdCBmcm9tIFwiQHZpdGVqcy9wbHVnaW4tcmVhY3RcIjtcbmltcG9ydCB7IFZpdGVQV0EgfSBmcm9tIFwidml0ZS1wbHVnaW4tcHdhXCI7XG5cbmV4cG9ydCBkZWZhdWx0IGRlZmluZUNvbmZpZyh7XG4gIGJhc2U6IFwiLi9cIixcbiAgcGx1Z2luczogW1xuICAgIHJlYWN0KCksXG4gICAgVml0ZVBXQSh7XG4gICAgICAvLyByZWdpc3RyYSBvIHNlcnZpY2Ugd29ya2VyIHNvemluaG8gZSBhdHVhbGl6YSBzZW0gcHJlY2lzYXIgcmVpbnN0YWxhciBvIGFwcFxuICAgICAgcmVnaXN0ZXJUeXBlOiBcImF1dG9VcGRhdGVcIixcbiAgICAgIC8vIGRlaXhhIGZ1bmNpb25hciBqXHUwMEUxIG5vIFwibnBtIHJ1biBkZXZcIiwgblx1MDBFM28gc1x1MDBGMyBubyBidWlsZCBkZSBwcm9kdVx1MDBFN1x1MDBFM29cbiAgICAgIGRldk9wdGlvbnM6IHsgZW5hYmxlZDogdHJ1ZSB9LFxuICAgICAgbWFuaWZlc3Q6IHtcbiAgICAgICAgbmFtZTogXCJNb3RvciBkZSBDb3RhIERpXHUwMEUxcmlhIFx1MjAxNCBQYW5kb3JhXCIsXG4gICAgICAgIHNob3J0X25hbWU6IFwiQ290YSBEaVx1MDBFMXJpYVwiLFxuICAgICAgICBkZXNjcmlwdGlvbjogXCJDXHUwMEUxbGN1bG8gZGUgcHJcdTAwRUFtaW8gZGUgcHJvZHVcdTAwRTdcdTAwRTNvIHBvciBjb3RhIGRpXHUwMEUxcmlhIFx1MjAxNCBQcm9qZXRvIFBhbmRvcmEgLyBSVCBBZ3JcdTAwRURjb2xhXCIsXG4gICAgICAgIHN0YXJ0X3VybDogXCIuL1wiLFxuICAgICAgICBkaXNwbGF5OiBcInN0YW5kYWxvbmVcIixcbiAgICAgICAgYmFja2dyb3VuZF9jb2xvcjogXCIjMUIxNjExXCIsXG4gICAgICAgIHRoZW1lX2NvbG9yOiBcIiMxQjE2MTFcIixcbiAgICAgICAgaWNvbnM6IFtcbiAgICAgICAgICB7IHNyYzogXCJpY29ucy9pY29uLTE5Mi5wbmdcIiwgc2l6ZXM6IFwiMTkyeDE5MlwiLCB0eXBlOiBcImltYWdlL3BuZ1wiIH0sXG4gICAgICAgICAgeyBzcmM6IFwiaWNvbnMvaWNvbi01MTIucG5nXCIsIHNpemVzOiBcIjUxMng1MTJcIiwgdHlwZTogXCJpbWFnZS9wbmdcIiB9LFxuICAgICAgICAgIHsgc3JjOiBcImljb25zL2ljb24tbWFza2FibGUtMTkyLnBuZ1wiLCBzaXplczogXCIxOTJ4MTkyXCIsIHR5cGU6IFwiaW1hZ2UvcG5nXCIsIHB1cnBvc2U6IFwibWFza2FibGVcIiB9LFxuICAgICAgICAgIHsgc3JjOiBcImljb25zL2ljb24tbWFza2FibGUtNTEyLnBuZ1wiLCBzaXplczogXCI1MTJ4NTEyXCIsIHR5cGU6IFwiaW1hZ2UvcG5nXCIsIHB1cnBvc2U6IFwibWFza2FibGVcIiB9LFxuICAgICAgICBdLFxuICAgICAgfSxcbiAgICB9KSxcbiAgXSxcbn0pO1xuIl0sCiAgIm1hcHBpbmdzIjogIjtBQUF3WCxTQUFTLG9CQUFvQjtBQUNyWixPQUFPLFdBQVc7QUFDbEIsU0FBUyxlQUFlO0FBRXhCLElBQU8sc0JBQVEsYUFBYTtBQUFBLEVBQzFCLE1BQU07QUFBQSxFQUNOLFNBQVM7QUFBQSxJQUNQLE1BQU07QUFBQSxJQUNOLFFBQVE7QUFBQTtBQUFBLE1BRU4sY0FBYztBQUFBO0FBQUEsTUFFZCxZQUFZLEVBQUUsU0FBUyxLQUFLO0FBQUEsTUFDNUIsVUFBVTtBQUFBLFFBQ1IsTUFBTTtBQUFBLFFBQ04sWUFBWTtBQUFBLFFBQ1osYUFBYTtBQUFBLFFBQ2IsV0FBVztBQUFBLFFBQ1gsU0FBUztBQUFBLFFBQ1Qsa0JBQWtCO0FBQUEsUUFDbEIsYUFBYTtBQUFBLFFBQ2IsT0FBTztBQUFBLFVBQ0wsRUFBRSxLQUFLLHNCQUFzQixPQUFPLFdBQVcsTUFBTSxZQUFZO0FBQUEsVUFDakUsRUFBRSxLQUFLLHNCQUFzQixPQUFPLFdBQVcsTUFBTSxZQUFZO0FBQUEsVUFDakUsRUFBRSxLQUFLLCtCQUErQixPQUFPLFdBQVcsTUFBTSxhQUFhLFNBQVMsV0FBVztBQUFBLFVBQy9GLEVBQUUsS0FBSywrQkFBK0IsT0FBTyxXQUFXLE1BQU0sYUFBYSxTQUFTLFdBQVc7QUFBQSxRQUNqRztBQUFBLE1BQ0Y7QUFBQSxJQUNGLENBQUM7QUFBQSxFQUNIO0FBQ0YsQ0FBQzsiLAogICJuYW1lcyI6IFtdCn0K
