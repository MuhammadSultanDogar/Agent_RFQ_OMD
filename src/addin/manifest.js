// Builds the Outlook add-in manifest from the template and ONE config value: PUBLIC_BASE_URL.
// Going live = set PUBLIC_BASE_URL to the public HTTPS address of the tool, then regenerate the manifest.
// No address is written anywhere else in the add-in code.
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

const TEMPLATE_PATH = fileURLToPath(new URL("../../addin/manifest.template.xml", import.meta.url));

/** Check the address and return it as scheme + host (+ port): no trailing slash, no path. */
export function normalizeBaseUrl(raw) {
  const s = String(raw ?? "").trim();
  if (!s) {
    throw new Error("PUBLIC_BASE_URL is not set. Set it to the public HTTPS address of the tool, for example https://rfq.example.com");
  }
  let u;
  try {
    u = new URL(s);
  } catch {
    throw new Error(`PUBLIC_BASE_URL "${s}" is not a valid address. Example: https://rfq.example.com`);
  }
  if (u.protocol !== "https:") {
    throw new Error(`PUBLIC_BASE_URL must start with https:// (Outlook only loads add-ins over HTTPS). Got "${s}".`);
  }
  if ((u.pathname && u.pathname !== "/") || u.search || u.hash) {
    throw new Error(`PUBLIC_BASE_URL must be the address only, with no path. Example: https://rfq.example.com (you gave "${s}").`);
  }
  if (u.username || u.password) throw new Error("PUBLIC_BASE_URL must not contain a user name or password.");
  return u.origin;
}

export function renderManifest(baseUrl) {
  const origin = normalizeBaseUrl(baseUrl);
  const xml = readFileSync(TEMPLATE_PATH, "utf8").replaceAll("{{BASE_URL}}", origin);
  if (/\{\{[^}]*\}\}/.test(xml)) throw new Error("The manifest template has a placeholder that was not replaced.");
  return xml;
}

export const TEMPLATE_FILE = TEMPLATE_PATH;
