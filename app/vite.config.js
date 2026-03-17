import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

export default defineConfig({
  plugins: [react()],

  // Local dev: proxy /api/* to Azure Functions Core Tools (port 7071)
  server: {
    port: 5173,
    proxy: {
      "/api": {
        target:       "http://localhost:7071",
        changeOrigin: true,
      },
    },
  },

  build: {
    outDir:    "dist",
    sourcemap: false,
    rollupOptions: {
      output: {
        // Split MSAL into its own chunk — helps CDN cache busting
        manualChunks: { msal: ["@azure/msal-browser", "@azure/msal-react"] },
      },
    },
  },
});
