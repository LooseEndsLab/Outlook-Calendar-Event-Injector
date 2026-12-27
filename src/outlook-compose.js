// Keep Outlook-specific DOM automation here. Outlook changes its DOM often; update selectors in this file only.
const PENDING_KEY = "pendingOutlookEvent";
const PENDING_MAX_AGE = 10 * 60 * 1000;
let attempted = false;

async function attemptSave() {
  if (attempted) return;
  const { pendingOutlookEvent: pending } = await chrome.storage.session.get(PENDING_KEY).catch(() => ({}));
  if (!pending || !pending.autoSave || Date.now() - pending.createdAt > PENDING_MAX_AGE) return;

  const titleField = findTitleField();
  if (!titleField || !titleMatches(titleField, pending.title)) return;
  const saveButton = findSaveButton();
  if (!saveButton) return;

  attempted = true;
  saveButton.click();
  await confirmSave(pending);
}

async function confirmSave(pending) {
  const deadline = Date.now() + 8_000;
  while (Date.now() < deadline) {
    await new Promise((resolve) => setTimeout(resolve, 400));
    if (!findTitleField() || !findSaveButton()) {
      await chrome.storage.session.remove(PENDING_KEY);
      chrome.runtime.sendMessage({ type: "outlook-save-success", title: pending.title });
      return;
    }
  }
  // Leave the record intact until it expires: no success notification without UI evidence.
}

function findTitleField() {
  const selectors = [
    'input[aria-label*="Add a title" i]',
    'input[placeholder*="title" i]',
    'input[name="subject"]',
    '[contenteditable="true"][aria-label*="title" i]'
  ];
  return selectors.map((selector) => document.querySelector(selector)).find(Boolean);
}

function titleMatches(field, expected) {
  const actual = (field.value || field.textContent || "").trim().toLocaleLowerCase();
  return actual === expected.trim().toLocaleLowerCase();
}

function findSaveButton() {
  return [...document.querySelectorAll('button, [role="button"]')].find((element) => {
    const text = `${element.getAttribute("aria-label") || ""} ${element.textContent || ""}`.trim().toLowerCase();
    return text === "save" || text.startsWith("save event");
  });
}

const observer = new MutationObserver(() => attemptSave());
observer.observe(document.documentElement, { childList: true, subtree: true });
attemptSave();
