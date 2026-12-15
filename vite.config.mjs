import * as devCerts from "office-addin-dev-certs";
import { defineConfig } from "vite";

export default defineConfig(async ({ command }) => {
  const httpsOptions = command === "serve" ? await devCerts.getHttpsServerOptions() : undefined;

  if (httpsOptions) {
    delete httpsOptions.ca;
  }

  return {
    build: {
      outDir: "dist",
      sourcemap: true,
      target: "es2022",
      rollupOptions: {
        input: "taskpane.html"
      }
    },
    server: {
      host: "localhost",
      port: 3000,
      strictPort: true,
      https: httpsOptions
    }
  };
});
