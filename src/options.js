const defaults = { backendUrl: "", defaultReminder: 30, autoSave: true };
const form = document.querySelector("form");
const status = document.querySelector("#status");
const backendUrlInput = document.querySelector("#backendUrl");
const backendTokenInput = document.querySelector("#backendToken");
const defaultReminderInput = document.querySelector("#defaultReminder");
const autoSaveInput = document.querySelector("#autoSave");

Promise.all([chrome.storage.sync.get(defaults), chrome.storage.local.get({ backendToken: "" })]).then(([settings, local]) => {
  backendUrlInput.value = settings.backendUrl;
  backendTokenInput.value = local.backendToken;
  defaultReminderInput.value = settings.defaultReminder;
  autoSaveInput.checked = settings.autoSave;
});
form.addEventListener("submit", async (event) => {
  event.preventDefault();
  const url = backendUrlInput.value.trim();
  if (!/^https:\/\//.test(url)) return show("Use an HTTPS backend URL.", true);
  const token = backendTokenInput.value.trim();
  if (token.length < 24) return show("Enter the backend access token.", true);
  const reminder = Number(defaultReminderInput.value);
  if (!Number.isInteger(reminder) || reminder < 0 || reminder > 10080) return show("Reminder must be 0–10080 minutes.", true);
  const originPattern = `${new URL(url).origin}/*`;
  const granted = await chrome.permissions.request({ origins: [originPattern] });
  if (!granted) return show("Permission for that backend URL is required.", true);
  await chrome.storage.sync.set({ backendUrl: url, defaultReminder: reminder, autoSave: autoSaveInput.checked });
  await chrome.storage.local.set({ backendToken: token });
  show("Saved.");
});
function show(message, isError = false) { status.textContent = message; status.className = isError ? "error" : ""; }
