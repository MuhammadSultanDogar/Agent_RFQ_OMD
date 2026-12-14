import "dotenv/config";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const PLACEHOLDER = "__PUBLIC_BASE_URL__";

/** The one address the manifest is allowed to contain. HTTPS site root, no path. */
export function publicOrigin(value) {
  const raw = String(value || "").trim();
  if (!raw) throw new Error("Set PUBLIC_BASE_URL to the public https address of this app.");
  let url;
  try {
    url = new URL(raw);
  } catch {
    throw new Error("PUBLIC_BASE_URL is not a valid address.");
  }
  if (url.protocol !== "https:") throw new Error("PUBLIC_BASE_URL must start with https://.");
  if (url.username || url.password) throw new Error("PUBLIC_BASE_URL must not include a username or password.");
  if (url.search || url.hash) throw new Error("PUBLIC_BASE_URL must not include a query or a hash.");
  if (url.pathname !== "/" && url.pathname !== "") throw new Error("PUBLIC_BASE_URL is the site root. Do not add a path.");
  return url.origin;
}

export function renderManifest(value) {
  const origin = publicOrigin(value);
  const template = readFileSync(join(root, "addin", "manifest.template.xml"), "utf8");
  if (!template.includes(PLACEHOLDER)) throw new Error("The manifest template has no address placeholder.");
  const xml = template.replaceAll(PLACEHOLDER, origin);
  if (xml.includes(PLACEHOLDER)) throw new Error("The manifest template was not fully filled.");
  return xml;
}

const invoked = process.argv[1] && process.argv[1].replaceAll("\\", "/").endsWith("/scripts/write-manifest.js");
if (invoked) {
  const xml = renderManifest(process.env.PUBLIC_BASE_URL);
  const out = join(root, "addin", "manifest.xml");
  writeFileSync(out, xml);
  console.log(`Wrote ${out}`);
}
