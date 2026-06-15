import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// Static SPA build. Output goes to /dist — point your host at that folder.
export default defineConfig({
  plugins: [react()],
  build: {
    outDir: "dist",
  },
});
