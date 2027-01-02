import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";

export default defineConfig({
  worker: { format: "es" },
  plugins: [
    react(),
    {
      // ERP ships standalone Tailwind and global resets. The OS already scans
      // ERP components, so only load its own styles, even after sync:erp.
      name: "hanabok-erp-styles",
      enforce: "pre",
      transform(css, id) {
        if (!id.split("?")[0].endsWith("/src/modules/erp/index.css")) return;
        const styles = css
          .replace(/^@(?:import "tailwindcss"|source)\s+[^;]*;/gm, "")
          .replaceAll("../font/", "/fonts/");
        const start = styles.indexOf(":root");
        if (start < 0) this.error("ERP stylesheet is missing its root rules");
        const scoped = styles.slice(start)
          .replace(/:root|@theme|\bbody(?=\s*\{)/g, "&");
        return `${styles.slice(0, start)}\n.erp-workspace {\n${scoped}\n}`;
      },
    },
    {
      // Office CSS references ../../font/ relative to hanabok-office/src/styles/,
      // while hanabok-os serves synced fonts from public/fonts/ (/fonts/).
      name: "hanabok-office-styles",
      enforce: "pre",
      transform(css, id) {
        if (!id.split("?")[0].endsWith("/src/modules/office/styles/office.css")) return;
        return css.replaceAll("../../font/", "/fonts/");
      },
    },
    tailwindcss(),
  ],
  // Keep each BetterOffice WASM/font asset URL relative to its package during dev.
  optimizeDeps: {
    exclude: [
      "@betteroffice/fonts",
      "@betteroffice/docx",
      "@betteroffice/xlsx",
      "@betteroffice/pptx",
      "@betteroffice/docx-react",
      "@betteroffice/xlsx-react",
      "@betteroffice/pptx-react",
    ],
  },
  build: {
    outDir: "dist",
    sourcemap: false,
    rollupOptions: {
      output: {
        manualChunks: {
          firebase: ["firebase/app", "firebase/auth", "firebase/firestore"],
          officeEngines: ["docx", "exceljs", "pdf-lib", "pptxgenjs"],
        },
      },
    },
  },
  server: {
    port: 5175,
    strictPort: false,
  },
});
