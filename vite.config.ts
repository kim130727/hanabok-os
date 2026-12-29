import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";

export default defineConfig({
  plugins: [react(), tailwindcss()],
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
