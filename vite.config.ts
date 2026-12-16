import { resolve } from "node:path";
import { defineConfig } from "vite";

export default defineConfig({
  base: "/triage/",
  build: {
    modulePreload: { polyfill: false },
    rollupOptions: {
      input: {
        main: resolve(import.meta.dirname, "index.html"),
      },
    },
  },
});
