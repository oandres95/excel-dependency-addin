import * as devCerts from "office-addin-dev-certs";
import { defineConfig } from "vite";

export default defineConfig(async ({ command }) => ({
  build: {
    outDir: "dist",
    sourcemap: true,
    target: "es2022",
    rollupOptions: {
      input: "taskpane.html"
    }
  },
  server: {
    host: "0.0.0.0",
    port: 3000,
    https: command === "serve" ? await devCerts.getHttpsServerOptions() : undefined
  }
}));
