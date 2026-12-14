// Writes the Outlook add-in manifest for the address in PUBLIC_BASE_URL.
//
//   node tools/make_addin_manifest.js                      uses PUBLIC_BASE_URL from .env or the environment
//   node tools/make_addin_manifest.js --url <address>      uses this address instead (for a test host)
//   node tools/make_addin_manifest.js --out some/file.xml  changes the output file
//
// Output default: addin/generated/manifest.xml (not committed to Git).
// This script only writes a file. It does not install, upload or register anything.
import "dotenv/config";
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { renderManifest, normalizeBaseUrl } from "../src/addin/manifest.js";

const arg = (name) => {
  const i = process.argv.indexOf(name);
  return i > -1 ? process.argv[i + 1] : undefined;
};

try {
  const url = arg("--url") ?? process.env.PUBLIC_BASE_URL;
  const xml = renderManifest(url);
  const out = resolve(arg("--out") ?? fileURLToPath(new URL("../addin/generated/manifest.xml", import.meta.url)));
  mkdirSync(dirname(out), { recursive: true });
  writeFileSync(out, xml);
  console.log(`Manifest written: ${out}`);
  console.log(`Tool address in it: ${normalizeBaseUrl(url)}`);
  console.log(`Task pane: ${normalizeBaseUrl(url)}/addin/taskpane.html`);
} catch (e) {
  console.error(`Error: ${e.message}`);
  process.exit(1);
}
