import { defineConfig } from "vite";
import { resolve } from "path";
import { viteSingleFile } from "vite-plugin-singlefile";

/**
 * Dual build configuration for Pixso Plugin runtime:
 * 1. UI build (default): bundles index.html + main.ts + ui.css + PptxGenJS
 *    into a single self-contained dist/ui.html (via vite-plugin-singlefile).
 * 2. Plugin build (BUILD_TARGET=plugin): bundles src/plugin.ts into a single
 *    IIFE dist/code.js compatible with Pixso's QuickJS sandbox.
 */
export default defineConfig(() => {
  if (process.env.BUILD_TARGET === "plugin") {
    return {
      build: {
        target: "es2020",
        lib: {
          entry: resolve(__dirname, "src/plugin.ts"),
          name: "PixsoIO",
          fileName: () => "code.js",
          formats: ["iife"],
        },
        outDir: "dist",
        emptyOutDir: false,
        minify: false,
      },
    };
  }

  return {
    base: "./",
    plugins: [viteSingleFile()],
    build: {
      target: "es2020",
      outDir: "dist",
      emptyOutDir: true,
      assetsInlineLimit: 100_000_000,
      cssCodeSplit: false,
      rollupOptions: {
        input: {
          ui: resolve(__dirname, "ui.html"),
        },
      },
    },
  };
});
