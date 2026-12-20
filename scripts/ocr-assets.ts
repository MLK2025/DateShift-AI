import { createReadStream } from "node:fs";
import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import type { Plugin } from "vite";

const require = createRequire(import.meta.url);
const packageRoot = (name: string) => dirname(require.resolve(`${name}/package.json`));

export function ocrAssets(): Plugin {
  const folder = "ocr/v7/";
  const tesseract = packageRoot("tesseract.js");
  const core = packageRoot("tesseract.js-core");
  const data = packageRoot("@tesseract.js-data/eng");
  const files = {
    "worker.min.js": join(tesseract, "dist/worker.min.js"),
    "tesseract-core-lstm.js": join(core, "tesseract-core-lstm.js"),
    "tesseract-core-lstm.wasm": join(core, "tesseract-core-lstm.wasm"),
    "eng.traineddata.gz": join(data, "4.0.0_best_int/eng.traineddata.gz"),
    "tesseract-license.txt": join(tesseract, "LICENSE.md"),
    "tesseract-core-license.txt": join(core, "LICENSE"),
  };
  return {
    name: "dateshift-ocr-assets",
    configureServer(server) {
      const prefix = `${server.config.base}${folder}`;
      server.middlewares.use((request, response, next) => {
        const path = request.url?.split("?")[0] ?? "";
        if (!path.startsWith(prefix)) return next();
        const name = path.slice(prefix.length) as keyof typeof files;
        if (!Object.hasOwn(files, name)) return next();
        const type = name.endsWith(".wasm") ? "application/wasm" : name.endsWith(".js") ? "text/javascript" : "application/octet-stream";
        response.setHeader("Content-Type", type);
        createReadStream(files[name]).on("error", next).pipe(response);
      });
    },
    async generateBundle() {
      if (this.environment.name !== "client") return;
      for (const [name, path] of Object.entries(files)) {
        this.emitFile({ type: "asset", fileName: folder + name, source: await readFile(path) });
      }
    },
  };
}
