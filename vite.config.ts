import { readFileSync } from "fs";
import { dirname, join } from "path";
import { fileURLToPath } from "url";
import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

const pkg = JSON.parse(readFileSync(join(dirname(fileURLToPath(import.meta.url)), "package.json"), "utf8"));
const appVersion = process.env.WIDGET_VERSION || pkg.version || "0.0.0";

export default defineConfig(({ mode }) => {
  const widget = mode === "widget";
  return {
    plugins: [
      react(),
      widget && {
        name: "zoho-widget-html",
        apply: "build" as const,
        transformIndexHtml: {
          order: "post" as const,
          handler(html: string) {
            return html
              .replace(/<link[^>]*rel="stylesheet"[^>]*>/g, '<link rel="stylesheet" href="css/styles.css">')
              .replace(/\ssrc="\.\/js\//g, ' src="js/')
              .replace(/\shref="\.\/css\//g, ' href="css/');
          },
        },
      },
    ].filter(Boolean),
    define: {
      __APP_VERSION__: JSON.stringify(appVersion),
    },
    base: widget ? "./" : "/",
    build: widget
      ? {
          emptyOutDir: false,
          rollupOptions: {
            output: {
              entryFileNames: "js/widget.js",
              chunkFileNames: "js/[name].js",
              assetFileNames: (asset) => {
                const fileName = asset.names?.[0] || asset.name || "";
                return fileName.endsWith(".css") ? "css/styles.css" : "assets/[name][extname]";
              },
            },
          },
        }
      : undefined,
    server: {
      port: 5173,
      proxy: {
        "/api": {
          target: "https://127.0.0.1:3001",
          secure: false,
          changeOrigin: true,
        },
      },
    },
  };
});
