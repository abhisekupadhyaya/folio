import { build } from "esbuild"
import { Resvg } from "@resvg/resvg-js"
import { readFileSync, writeFileSync } from "node:fs"
const options = { bundle: true, minify: true, legalComments: "none", logLevel: "info" }
await Promise.all([
  build({
    ...options,
    entryPoints: ["src/extension.ts", "src/worker.ts"],
    platform: "node",
    target: "node20",
    external: ["vscode"],
    outdir: "dist",
  }),
  build({
    ...options,
    entryPoints: ["web/app.ts"],
    platform: "browser",
    target: "chrome120",
    outdir: "dist",
  }),
  build({
    ...options,
    entryPoints: ["src/engine.ts"],
    platform: "node",
    target: "node20",
    outfile: "dist/test/engine.cjs",
  }),
])
writeFileSync("media/icon.png", new Resvg(readFileSync("media/icon.svg")).render().asPng())
