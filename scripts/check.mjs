// Checks dist/: the manifest against Paperclip's own schema, and that nothing outside Node's
// built-ins (worker, from esbuild's metafile) or the host-provided modules (UI) is imported.
import { readFile } from "node:fs/promises";
import { pluginManifestV1Schema } from "@paperclipai/shared";

const pkg = JSON.parse(await readFile("package.json", "utf8"));
const manifest = (await import(new URL("../dist/manifest.js", import.meta.url))).default;
const failures = [];

const parsed = pluginManifestV1Schema.safeParse(manifest);
if (!parsed.success) failures.push(`manifest: ${JSON.stringify(parsed.error.issues)}`);
if (manifest.version !== pkg.version) failures.push(`manifest version ${manifest.version} != package.json ${pkg.version}`);

// The worker: what esbuild left external (scripts/build.mjs writes its metafile).
const meta = JSON.parse(await readFile("build/meta.json", "utf8"));
const external = (meta.outputs["dist/worker.js"]?.imports ?? []).filter((i) => i.external).map((i) => i.path);
const badWorker = external.filter((s) => !s.startsWith("node:"));
if (badWorker.length) failures.push(`worker imports non-built-ins at runtime: ${[...new Set(badWorker)].join(", ")}`);
// The UI is hand-written ESM: its top-level imports must be modules the host provides.
const ui = await readFile("dist/ui/index.js", "utf8");
const uiImports = [...ui.matchAll(/^\s*import\s[^;]*?from\s*["']([^"']+)["']|^\s*import\s*["']([^"']+)["']/gm)].map((m) => m[1] ?? m[2]);
const badUi = uiImports.filter((s) => !["react", "@paperclipai/plugin-sdk/ui"].includes(s));
if (!uiImports.length) failures.push("ui: no imports found (check the pattern)");
if (badUi.length) failures.push(`ui imports modules the host doesn't provide: ${badUi.join(", ")}`);
if (Object.keys(pkg.dependencies ?? {}).length) failures.push("package.json has runtime dependencies");

if (failures.length) {
  console.error(failures.join("\n"));
  process.exit(1);
}
console.log(`ok: ${manifest.id} ${manifest.version}, ${manifest.apps.length} connectors, ${manifest.ui.slots.length} UI slots`);
