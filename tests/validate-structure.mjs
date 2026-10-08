import { access, readFile } from "node:fs/promises";
import { resolve } from "node:path";
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const manifest = JSON.parse(await readFile(resolve(root, "manifest.json"), "utf8"));
const failures = [];
const requiredPermissions = ["activeTab", "tabs", "scripting", "storage", "notifications"];
for (const permission of requiredPermissions) if (!manifest.permissions?.includes(permission)) failures.push(`missing permission: ${permission}`);
if (manifest.manifest_version !== 3) failures.push("manifest is not MV3");
if (manifest.background?.service_worker !== "src/background.js") failures.push("background service worker is missing");
if (!manifest.options_page || !manifest.content_scripts?.some((entry) => entry.js?.includes("src/outlook-compose.js"))) failures.push("options or Outlook content script is missing");

const referenced = ["src/background.js", "src/options.html", "src/options.js", "src/options.css", "src/outlook-compose.js", "worker/src/index.js", "icon.svg"];
for (const file of referenced) {
  try { await access(resolve(root, file)); } catch { failures.push(`missing file: ${file}`); }
}
for (const file of ["src/background.js", "src/options.js", "src/outlook-compose.js", "worker/src/index.js"]) {
  try { execFileSync(process.execPath, ["--check", resolve(root, file)], { stdio: "pipe" }); } catch { failures.push(`JavaScript syntax failure: ${file}`); }
}
const background = await readFile(resolve(root, "src/background.js"), "utf8");
const worker = await readFile(resolve(root, "worker/src/index.js"), "utf8");
if (/OPENAI_API_KEY\s*[:=]\s*["']/.test(background)) failures.push("an API key appears to be embedded in the extension");
if (!worker.includes("env.OPENAI_API_KEY")) failures.push("worker does not use an environment secret");
if (!worker.includes("env.BACKEND_TOKEN")) failures.push("worker does not require a backend access token");
if (!background.includes("currentTimeContext")) failures.push("extension does not provide current time context");
if (!worker.includes("currentTime.localDate")) failures.push("worker does not resolve ambiguous dates using current time");
if (failures.length) throw new Error(`Structure validation failed:\n- ${failures.join("\n- ")}`);
console.log("Structure validation passed.");
