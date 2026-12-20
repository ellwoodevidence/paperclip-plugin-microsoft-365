// Builds dist/: the worker bundled with the plugin SDK (so the package has no runtime
// dependencies and installs from a plain directory), the manifest and the UI copied as written.
import { build } from "esbuild";
import { cp, mkdir, rm, writeFile } from "node:fs/promises";

await rm("dist", { recursive: true, force: true });
const result = await build({
  entryPoints: ["src/worker.js"],
  outfile: "dist/worker.js",
  bundle: true,
  platform: "node",
  format: "esm",
  target: "node24",
  // CommonJS dependencies inside an ESM bundle need require().
  banner: { js: 'import { createRequire as __createRequire } from "node:module"; const require = __createRequire(import.meta.url);' },
  legalComments: "eof",
  logLevel: "warning",
  metafile: true,
});
// What the bundle still imports at runtime, for scripts/check.mjs.
await mkdir("build", { recursive: true });
await writeFile("build/meta.json", JSON.stringify(result.metafile));
await mkdir("dist/ui", { recursive: true });
await cp("src/manifest.js", "dist/manifest.js");
await cp("src/ui/index.js", "dist/ui/index.js");
console.log("built dist/");
