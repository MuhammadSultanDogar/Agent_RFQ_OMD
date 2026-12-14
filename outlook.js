import { spawn } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { bestBody } from "./parseMail.js";

function fail(message, statusCode = 400) {
  const err = new Error(message);
  err.statusCode = statusCode;
  return err;
}

function messageFor(output) {
  const text = String(output || "");
  if (text.includes("CLASSIC_OUTLOOK_MISSING")) {
    return "Classic Outlook is not available. Copy the message and use Read clipboard. The New Outlook switch at the top of Outlook turns classic Outlook back on, and then a drag includes the message and any PDF.";
  }
  if (text.includes("NO_SELECTION")) {
    return "No email is selected in classic Outlook. Select the message, then click Read selected Outlook message again.";
  }
  if (text.includes("NOT_MAIL")) return "The selected Outlook item is not an email.";
  return "Could not read the selected Outlook message.";
}

function runPowerShell(script) {
  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", [
      "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File", script,
    ], { windowsHide: true });
    let out = "";
    const timer = setTimeout(() => {
      spawn("taskkill.exe", ["/PID", String(child.pid), "/T", "/F"], { windowsHide: true });
      reject(fail("Outlook did not respond. Close any Outlook dialog and try again."));
    }, 40000);
    child.stdout.on("data", (chunk) => { out += chunk; });
    child.stderr.on("data", (chunk) => { out += chunk; });
    child.on("error", (err) => { clearTimeout(timer); reject(err); });
    child.on("close", (code) => {
      clearTimeout(timer);
      if (code === 0) resolve(out);
      else reject(fail(messageFor(out)));
    });
  });
}

function asList(value) {
  if (!value) return [];
  return Array.isArray(value) ? value : [value];
}

function headerSafe(value) {
  return String(value || "").replace(/[\r\n]+/g, " ").trim();
}

function formatAddr(person) {
  const email = headerSafe(person?.email);
  const name = headerSafe(person?.name);
  if (name && email) return `${name.replace(/"/g, "")} <${email}>`;
  return email || name;
}

function wrapBase64(buf) {
  return buf.toString("base64").replace(/.{76}/g, "$&\r\n");
}

export function buildEml({ from, to = [], cc = [], subject, body, attachments = [] }) {
  const boundary = `omd-${Date.now().toString(16)}`;
  const headers = [
    `From: ${formatAddr(from) || "unknown"}`,
    `To: ${to.map(formatAddr).filter(Boolean).join(", ") || "undisclosed-recipients:;"}`,
    cc.length ? `Cc: ${cc.map(formatAddr).filter(Boolean).join(", ")}` : "",
    `Subject: ${headerSafe(subject)}`,
    "MIME-Version: 1.0",
    `Content-Type: multipart/mixed; boundary="${boundary}"`,
  ].filter(Boolean);
  const parts = [
    `--${boundary}`,
    'Content-Type: text/plain; charset="utf-8"',
    "Content-Transfer-Encoding: base64",
    "",
    wrapBase64(Buffer.from(body || "", "utf8")),
  ];
  for (const file of attachments) {
    const name = headerSafe(file.filename).replace(/"/g, "") || "attachment";
    const type = name.toLowerCase().endsWith(".pdf") ? "application/pdf" : "application/octet-stream";
    parts.push(
      `--${boundary}`,
      `Content-Type: ${type}; name="${name}"`,
      `Content-Disposition: attachment; filename="${name}"`,
      "Content-Transfer-Encoding: base64",
      "",
      wrapBase64(file.content),
    );
  }
  parts.push(`--${boundary}--`, "");
  return Buffer.from(`${headers.join("\r\n")}\r\n\r\n${parts.join("\r\n")}`, "utf8");
}

/** Read the selected classic Outlook message as an .eml, with its attachments. */
export async function readSelectedOutlookMessage() {
  const dir = await mkdtemp(join(tmpdir(), "omd-rfq-"));
  const scriptPath = join(dir, "read.ps1");
  const psDir = dir.replace(/'/g, "''");
  const script = `
$ErrorActionPreference = "Stop"
$out = '${psDir}'
$atts = Join-Path $out 'atts'
New-Item -ItemType Directory -Force -Path $atts | Out-Null
try { $outlook = New-Object -ComObject Outlook.Application } catch { Write-Output "CLASSIC_OUTLOOK_MISSING"; exit 2 }
$explorer = $outlook.ActiveExplorer()
if ($null -eq $explorer -or $explorer.Selection.Count -lt 1) { Write-Output "NO_SELECTION"; exit 3 }
$item = $explorer.Selection.Item(1)
if ($item.Class -ne 43) { Write-Output "NOT_MAIL"; exit 4 }
function SmtpOf($entry, $fallback) {
  try {
    if ($null -eq $entry) { return $fallback }
    if ($entry.Type -eq 'SMTP') { return $entry.Address }
    try {
      $tag = $entry.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x39FE001F')
      if ($tag) { return $tag }
    } catch {}
    $user = $entry.GetExchangeUser()
    if ($user -and $user.PrimarySmtpAddress) { return $user.PrimarySmtpAddress }
  } catch {}
  return $fallback
}
$fromEmail = ''
try { $fromEmail = $item.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x5D01001F') } catch {}
if (-not $fromEmail) {
  try { $fromEmail = SmtpOf $item.Sender $item.SenderEmailAddress } catch { $fromEmail = $item.SenderEmailAddress }
}
$to = @(); $cc = @()
foreach ($r in @($item.Recipients)) {
  $addr = SmtpOf $r.AddressEntry $r.Address
  $person = @{ name = [string]$r.Name; email = [string]$addr }
  if ($r.Type -eq 2) { $cc += $person } else { $to += $person }
}
$files = @()
$n = 0
foreach ($att in @($item.Attachments)) {
  $n++
  $name = [IO.Path]::GetFileName([string]$att.FileName)
  if (-not $name) { $name = "attachment$n" }
  $name = ($name -replace '[<>:"/\\\\|?*]', '_')
  $dest = Join-Path $atts $name
  if (Test-Path $dest) { $name = "$n-$name"; $dest = Join-Path $atts $name }
  try { $att.SaveAsFile($dest); $files += $name } catch {}
}
$manifest = @{
  subject = [string]$item.Subject
  fromName = [string]$item.SenderName
  fromEmail = [string]$fromEmail
  to = @($to)
  cc = @($cc)
  sent = if ($item.SentOn) { $item.SentOn.ToString('o') } else { '' }
  body = ''
  html = ''
  attachments = @($files)
}
try { $manifest.body = [string]$item.Body } catch {}
try { $manifest.html = [string]$item.HTMLBody } catch {}
$manifest | ConvertTo-Json -Depth 6 -Compress | Set-Content -Path (Join-Path $out 'mail.json') -Encoding UTF8
Write-Output "OK"
`;
  try {
    await writeFile(scriptPath, script, "utf8");
    await runPowerShell(scriptPath);
    let raw = await readFile(join(dir, "mail.json"), "utf8");
    if (raw.charCodeAt(0) === 0xfeff) raw = raw.slice(1);
    const data = JSON.parse(raw);
    const attachments = [];
    for (const name of asList(data.attachments)) {
      const safe = String(name || "").replace(/[/\\]/g, "");
      if (!safe) continue;
      attachments.push({ filename: safe, content: await readFile(join(dir, "atts", safe)) });
    }
    const buffer = buildEml({
      from: { name: data.fromName, email: data.fromEmail },
      to: asList(data.to),
      cc: asList(data.cc),
      subject: data.subject,
      body: bestBody(data.body, data.html),
      attachments,
    });
    return { name: "message.eml", buffer };
  } catch (err) {
    if (err && err.code === "ENOENT") throw fail("Outlook did not save the message.");
    throw err;
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}
