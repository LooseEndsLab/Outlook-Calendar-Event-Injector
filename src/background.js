const DEFAULTS = {
  backendUrl: "",
  defaultReminder: 30,
  autoSave: true,
  timezone: "America/Los_Angeles"
};

const MAX_IMAGE_BYTES = 5_500_000;

// The pending event and duplicate fingerprints live in memory only (storage.session), never on disk.
// The Outlook content script needs read access to it.
chrome.storage.session.setAccessLevel({ accessLevel: "TRUSTED_AND_UNTRUSTED_CONTEXTS" });

chrome.runtime.onInstalled.addListener(async () => {
  const existing = await chrome.storage.sync.get(DEFAULTS);
  await chrome.storage.sync.set(existing);
  // Erase what earlier versions saved to disk.
  await chrome.storage.local.remove(["recentEvents", "pendingOutlookEvent"]);
});

chrome.action.onClicked.addListener(async (tab) => {
  try {
    if (!tab.id || !tab.url || !/^https?:/.test(tab.url)) {
      throw new Error("Open a normal web page before adding an event.");
    }
    const settings = await getSettings();
    if (!settings.backendUrl) {
      await chrome.runtime.openOptionsPage();
      throw new Error("Add your extraction backend URL in Settings first.");
    }

    await chrome.action.setBadgeText({ tabId: tab.id, text: "…" });
    const [screenshot, pageContext] = await Promise.all([
      chrome.tabs.captureVisibleTab(tab.windowId, { format: "jpeg", quality: 80 }),
      getPageContext(tab.id)
    ]);
    if (screenshot.length > MAX_IMAGE_BYTES) throw new Error("Screenshot is too large; zoom in and try again.");

    if (!settings.backendToken) throw new Error("Add your backend access token in Settings first.");
    const event = await extractEvent(settings, screenshot, pageContext);
    validateEvent(event);
    event.reminderMinutes = numberOr(event.reminderMinutes, settings.defaultReminder);
    event.timezone = settings.timezone;
    event.sourceUrl = tab.url;
    const fingerprint = await fingerprintFor(event);
    const isDuplicate = await recentlyAdded(fingerprint);
    if (isDuplicate) throw new Error("This event was already added recently.");

    await openOutlookCompose(event, fingerprint, settings.autoSave);
    await remember(fingerprint);
    await notify("Event ready", settings.autoSave ? "Opening Outlook and saving the event…" : "Opening a prefilled Outlook event.");
  } catch (error) {
    await notify("Couldn’t add event", error.message || "Try again.");
  } finally {
    if (tab.id) {
      await chrome.action.setBadgeText({ tabId: tab.id, text: "" });
    }
  }
});

chrome.runtime.onMessage.addListener((message) => {
  if (message?.type === "outlook-save-success") {
    notify("Event saved", `Saved “${message.title}” to Outlook.`);
  }
});

async function getPageContext(tabId) {
  const [{ result }] = await chrome.scripting.executeScript({
    target: { tabId },
    func: () => ({
      title: document.title,
      url: location.href,
      selection: getSelection()?.toString().slice(0, 3000) || "",
      description: document.querySelector('meta[name="description"]')?.content || "",
      visibleText: document.body?.innerText?.replace(/\s+/g, " ").slice(0, 7000) || ""
    })
  });
  return result;
}

async function getSettings() {
  const [synced, local] = await Promise.all([
    chrome.storage.sync.get(DEFAULTS),
    chrome.storage.local.get({ backendToken: "" })
  ]);
  return { ...synced, ...local };
}

async function extractEvent(settings, screenshot, pageContext) {
  const currentTime = currentTimeContext(settings.timezone);
  const response = await fetch(settings.backendUrl, {
    method: "POST",
    headers: { "Content-Type": "application/json", "Authorization": `Bearer ${settings.backendToken}` },
    body: JSON.stringify({ screenshot, pageContext, timezone: settings.timezone, defaultReminder: settings.defaultReminder, currentTime })
  });
  if (!response.ok) throw new Error(`Extraction service returned ${response.status}.`);
  const body = await response.json();
  if (!body?.event) throw new Error("Extraction service returned no event.");
  return body.event;
}

function currentTimeContext(timezone) {
  const now = new Date();
  const parts = Object.fromEntries(new Intl.DateTimeFormat("en-US", {
    timeZone: timezone,
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hourCycle: "h23"
  }).formatToParts(now).filter(({ type }) => type !== "literal").map(({ type, value }) => [type, value]));
  return {
    instant: now.toISOString(),
    localDate: `${parts.year}-${parts.month}-${parts.day}`,
    localDateTime: `${parts.year}-${parts.month}-${parts.day}T${parts.hour}:${parts.minute}:${parts.second}`
  };
}

function validateEvent(event) {
  for (const field of ["title", "start", "end"]) if (!event[field] || typeof event[field] !== "string") throw new Error(`Missing ${field} in extracted event.`);
  if (Number.isNaN(Date.parse(event.start)) || Number.isNaN(Date.parse(event.end))) throw new Error("The extracted date is invalid.");
  if (Date.parse(event.end) <= Date.parse(event.start)) throw new Error("Event end must be after its start.");
}

function numberOr(value, fallback) {
  const number = Number(value);
  return Number.isInteger(number) && number >= 0 && number <= 10080 ? number : fallback;
}

async function fingerprintFor(event) {
  const input = `${event.title}|${event.start}|${event.end}|${event.location || ""}`.toLowerCase();
  const bytes = new TextEncoder().encode(input);
  const hash = await crypto.subtle.digest("SHA-256", bytes);
  return [...new Uint8Array(hash)].map((n) => n.toString(16).padStart(2, "0")).join("");
}

async function recentlyAdded(fingerprint) {
  const { recentEvents = {} } = await chrome.storage.session.get("recentEvents");
  const now = Date.now();
  const retained = Object.fromEntries(Object.entries(recentEvents).filter(([, timestamp]) => now - timestamp < 24 * 60 * 60 * 1000));
  await chrome.storage.session.set({ recentEvents: retained });
  return Boolean(retained[fingerprint]);
}

async function remember(fingerprint) {
  const { recentEvents = {} } = await chrome.storage.session.get("recentEvents");
  recentEvents[fingerprint] = Date.now();
  await chrome.storage.session.set({ recentEvents });
}

async function openOutlookCompose(event, fingerprint, autoSave) {
  const params = new URLSearchParams({
    subject: event.title,
    startdt: new Date(event.start).toISOString(),
    enddt: new Date(event.end).toISOString(),
    body: event.description || "",
    location: event.location || "",
    reminderminutesbeforestart: String(event.reminderMinutes),
    sci: fingerprint
  });
  const pending = { fingerprint, title: event.title, createdAt: Date.now(), autoSave, reminderMinutes: event.reminderMinutes };
  await chrome.storage.session.set({ pendingOutlookEvent: pending });
  await chrome.tabs.create({ url: `https://outlook.office.com/calendar/0/deeplink/compose?${params}` });
}

async function notify(title, message) {
  // Chrome notifications can't render SVG icons, and a relative path would resolve against src/.
  const iconUrl = chrome.runtime.getURL("icons/icon-128.png");
  try {
    await chrome.notifications.create({ type: "basic", iconUrl, title, message, priority: 1 });
  } catch (error) {
    // A failed notification must not make a successful event look like a failure.
    console.error("Could not show notification:", error);
  }
}
