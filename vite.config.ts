import { resolve } from "node:path";
import { defineConfig } from "vite";

export default defineConfig({
  base: "/triage/",
  build: {
    rollupOptions: {
      input: {
        main: resolve(import.meta.dirname, "index.html"),
      },
    },
  },
});
