import {
  createNestablePublicClientApplication,
  InteractionRequiredAuthError
} from "@azure/msal-browser";

const DAILY_ELEMENT_LIMIT = 10;
const MONTHLY_ELEMENT_LIMIT = 5000;
const GRAPH_SCOPE = "Calendars.ReadBasic";
const LOOKAHEAD_DAYS = 30;

let currentAppointment = null;
let mapsLibraryPromise = null;
let msalPromise = null;
let routeActionInProgress = false;
let departureBlock = null;

class RouteUsageError extends Error {}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Outlook) {
    setStatus("estimate-status", "Open this pane from an Outlook appointment.");
    return;
  }

  initializeSettings();
  document.getElementById("estimate-button").addEventListener("click", () => runRouteAction(estimateCurrentTrip));
  document.getElementById("gaps-button").addEventListener("click", () => runRouteAction(checkCalendarGaps));
  document.getElementById("save-settings").addEventListener("click", saveSettings);
  document.getElementById("departure-block-button").addEventListener("click", openDepartureBlock);
  for (const id of ["origin", "destination", "return-destination"]) {
    document.getElementById(id).addEventListener("input", clearTripPlan);
  }
  document.getElementById("origin").value = localStorage.getItem("ott.origin") || "";
  document.getElementById("origin").addEventListener("change", (event) => {
    localStorage.setItem("ott.origin", event.target.value.trim());
  });

  const item = Office.context.mailbox.item;
  if (!item) {
    setStatus("estimate-status", "Select or open an appointment to view its details.");
    return;
  }

  try {
    const [subject, location, start, end] = await Promise.all([
      readItemField(item.subject),
      readItemField(item.location),
      readItemField(item.start),
      readItemField(item.end)
    ]);
    currentAppointment = {
      subject: subject || "Untitled appointment",
      location: location || "",
      start: toDate(start),
      end: toDate(end)
    };
    setText("subject", currentAppointment.subject);
    setText("location", currentAppointment.location || "No location set");
    setText("start", formatDate(currentAppointment.start));
    setText("end", formatDate(currentAppointment.end));
    document.getElementById("destination").value = currentAppointment.location;
    setStatus("estimate-status", "Enter a starting point, then choose Plan this trip.");
  } catch (error) {
    console.error("Unable to read appointment details", error);
    setStatus("estimate-status", "Outlook could not provide the appointment details.");
  }
});

function initializeSettings() {
  document.getElementById("google-key").value = localStorage.getItem("ott.googleKey") || "";
  document.getElementById("entra-client-id").value = localStorage.getItem("ott.entraClientId") || "";
}

function saveSettings() {
  const googleKey = document.getElementById("google-key").value.trim();
  const clientId = document.getElementById("entra-client-id").value.trim();
  const reopenForNewKey = mapsLibraryPromise && googleKey !== (localStorage.getItem("ott.googleKey") || "");
  if (googleKey) localStorage.setItem("ott.googleKey", googleKey);
  else localStorage.removeItem("ott.googleKey");
  if (clientId) localStorage.setItem("ott.entraClientId", clientId);
  else localStorage.removeItem("ott.entraClientId");
  msalPromise = null;
  setStatus("settings-status", reopenForNewKey
    ? "Settings saved. Close and reopen Travel Time to use the updated key."
    : "Settings saved in this Outlook add-in's local storage.");
}

async function runRouteAction(action) {
  if (routeActionInProgress) return;
  routeActionInProgress = true;
  const controls = ["estimate-button", "gaps-button", "origin", "destination", "return-destination", "save-settings"]
    .map(id => document.getElementById(id));
  const previousStates = controls.map(control => control.disabled);
  controls.forEach(control => { control.disabled = true; });
  try {
    await action();
  } finally {
    controls.forEach((control, index) => { control.disabled = previousStates[index]; });
    routeActionInProgress = false;
  }
}

function clearTripPlan() {
  departureBlock = null;
  document.getElementById("departure-block-button").hidden = true;
  setStatus("return-status", "");
}

async function estimateCurrentTrip() {
  clearTripPlan();
  const origin = document.getElementById("origin").value.trim();
  const destination = document.getElementById("destination").value.trim();
  const returnDestination = document.getElementById("return-destination").value.trim() || origin;
  if (!origin || !destination) {
    setStatus("estimate-status", "Enter both a starting point and meeting address.");
    return;
  }

  try {
    const item = Office.context.mailbox.item;
    const [start, end] = await Promise.all([readItemField(item?.start), readItemField(item?.end)]);
    const meetingStart = toDate(start);
    const meetingEnd = toDate(end);
    if (!meetingStart || !meetingEnd || meetingEnd <= meetingStart || meetingStart <= new Date()) {
      setStatus("estimate-status", "Open a future meeting with a valid start and end time.");
      return;
    }

    setStatus("estimate-status", "Estimating both drives…");
    const outbound = await requestRoute(origin, destination, meetingStart);
    const leaveBy = new Date(meetingStart.getTime() - roundUpDriveMillis(outbound.durationMillis));
    const departureIsPast = leaveBy <= new Date();
    const departureLabel = departureIsPast ? "Leave now. Estimated departure was" : "Leave by";
    setStatus("estimate-status", `${departureLabel} ${formatDate(leaveBy)} · ${formatDuration(outbound.durationMillis)} drive.`);

    if (!departureIsPast && typeof item.start?.getAsync !== "function" &&
        typeof Office.context.mailbox.displayNewAppointmentForm === "function") {
      departureBlock = { start: leaveBy, end: meetingStart };
      document.getElementById("departure-block-button").hidden = false;
    }

    try {
      const inbound = await requestRoute(destination, returnDestination, meetingEnd);
      const backBy = new Date(meetingEnd.getTime() + roundUpDriveMillis(inbound.durationMillis));
      setStatus("return-status", `Back by ${formatDate(backBy)} if you leave when the meeting ends · ${formatDuration(inbound.durationMillis)} drive.`);
    } catch (error) {
      setStatus("return-status", `Return estimate unavailable. ${humanizeError(error)}`);
    }
  } catch (error) {
    setStatus("estimate-status", humanizeError(error));
  }
}

function roundUpDriveMillis(durationMillis) {
  return Math.max(1, Math.ceil(durationMillis / 60000)) * 60000;
}

function openDepartureBlock() {
  if (!departureBlock || departureBlock.start <= new Date()) {
    clearTripPlan();
    setStatus("estimate-status", "Plan the trip again to get an updated departure time.");
    return;
  }

  try {
    Office.context.mailbox.displayNewAppointmentForm({
      subject: "Drive to meeting",
      start: departureBlock.start,
      end: departureBlock.end,
      body: "Travel time from Outlook Travel Time. Review the time and set a reminder before saving."
    });
  } catch (error) {
    setStatus("estimate-status", `Could not open the Outlook calendar form. ${humanizeError(error)}`);
  }
}

async function checkCalendarGaps() {
  const resultBox = document.getElementById("gap-results");
  resultBox.replaceChildren();
  const clientId = localStorage.getItem("ott.entraClientId");
  if (!clientId) {
    setStatus("gaps-status", "Add the Microsoft Entra application (client) ID in Settings first.");
    return;
  }
  try {
    setStatus("gaps-status", "Reading your next 30 days of calendar details…");
    const events = await getUpcomingEvents(clientId);
    const pairs = [];
    for (let index = 0; index < events.length - 1; index += 1) {
      const first = events[index];
      const second = events[index + 1];
      if (!first.location || !second.location) continue;
      pairs.push({ first, second });
    }
    if (!pairs.length) {
      setStatus("gaps-status", "No consecutive meetings with locations were found in the next 30 days.");
      return;
    }
    setStatus("gaps-status", `Checking ${pairs.length} consecutive meeting gap${pairs.length === 1 ? "" : "s"}…`);
    let completed = 0;
    for (const pair of pairs) {
      const departure = new Date(Math.max(pair.first.end.getTime(), Date.now() + 30000));
      const availableMinutes = Math.floor((pair.second.start.getTime() - Math.max(pair.first.end.getTime(), Date.now())) / 60000);
      const card = createGapCard(pair.first, pair.second);
      resultBox.append(card);
      try {
        const route = await requestRoute(pair.first.location, pair.second.location, departure);
        const travelMinutes = Math.ceil(route.durationMillis / 60000);
        const outcome = pair.second.start.getTime() < Date.now() && pair.first.end.getTime() < Date.now()
          ? "The next meeting has already started."
          : availableMinutes < 0
            ? `The meetings overlap by ${Math.abs(availableMinutes)} min.`
          : availableMinutes < travelMinutes
            ? `Tight: ${availableMinutes} min available for about ${travelMinutes} min of driving.`
            : `${availableMinutes - travelMinutes} min remaining after about ${travelMinutes} min of driving.`;
        appendGapDetails(card, `${formatDuration(route.durationMillis)} drive · ${formatDistance(route.distanceMeters)}`, outcome);
      } catch (error) {
        appendGapDetails(card, humanizeError(error), "");
        if (error instanceof RouteUsageError) {
          setStatus("gaps-status", `Stopped after ${completed} of ${pairs.length} travel gaps. ${error.message}`);
          return;
        }
      }
      completed += 1;
      setStatus("gaps-status", `Checked ${completed} of ${pairs.length} travel gaps.`);
    }
    setStatus("gaps-status", `Finished checking ${completed} travel gap${completed === 1 ? "" : "s"}.`);
  } catch (error) {
    console.error("Calendar gap check failed", error);
    setStatus("gaps-status", humanizeError(error));
  }
}

async function getUpcomingEvents(clientId) {
  const msal = await getMsal(clientId);
  const request = { scopes: [GRAPH_SCOPE] };
  let tokenResult;
  try {
    tokenResult = await msal.acquireTokenSilent(request);
  } catch (error) {
    if (!(error instanceof InteractionRequiredAuthError)) throw error;
    tokenResult = await msal.acquireTokenPopup(request);
  }

  const from = new Date();
  const to = new Date(from.getTime() + LOOKAHEAD_DAYS * 24 * 60 * 60 * 1000);
  const url = new URL("https://graph.microsoft.com/v1.0/me/calendarView");
  url.searchParams.set("startDateTime", from.toISOString());
  url.searchParams.set("endDateTime", to.toISOString());
  url.searchParams.set("$select", "subject,location,start,end,isAllDay,isCancelled,showAs");
  url.searchParams.set("$orderby", "start/dateTime");
  url.searchParams.set("$top", "100");

  const events = [];
  let nextUrl = url.toString();
  while (nextUrl && events.length < 250) {
    const response = await fetch(nextUrl, {
      headers: {
        Authorization: `Bearer ${tokenResult.accessToken}`,
        Prefer: 'outlook.timezone="UTC"'
      }
    });
    if (!response.ok) throw new Error(await graphError(response));
    const data = await response.json();
    for (const event of data.value || []) {
      if (event.isAllDay || event.isCancelled || event.showAs === "free") continue;
      const start = parseUtcDateTime(event.start?.dateTime);
      const end = parseUtcDateTime(event.end?.dateTime);
      if (!start || !end) continue;
      events.push({
        subject: event.subject || "Untitled meeting",
        location: event.location?.displayName?.trim() || "",
        start,
        end
      });
    }
    nextUrl = data["@odata.nextLink"] || "";
  }
  return events.sort((a, b) => a.start - b.start);
}

async function getMsal(clientId) {
  if (!msalPromise) {
    msalPromise = createNestablePublicClientApplication({
      auth: {
        clientId,
        authority: "https://login.microsoftonline.com/common"
      },
      cache: { cacheLocation: "localStorage" }
    });
  }
  return msalPromise;
}

async function requestRoute(origin, destination, departureTime) {
  const { RouteMatrix } = await loadMapsLibrary();
  await reserveRouteElement();
  const request = {
    origins: [origin],
    destinations: [destination],
    travelMode: "DRIVING",
    routingPreference: "TRAFFIC_AWARE",
    fields: ["durationMillis", "distanceMeters", "condition"]
  };
  if (departureTime && departureTime.getTime() > Date.now() + 60000) request.departureTime = departureTime;
  const { matrix } = await RouteMatrix.computeRouteMatrix(request);
  const route = matrix.rows?.[0]?.items?.[0];
  if (!route || route.condition !== "ROUTE_EXISTS") throw new Error("Google could not find a driving route for these locations.");
  if (!Number.isFinite(route.durationMillis) || route.durationMillis < 0) {
    throw new Error("Google did not return a usable driving duration.");
  }
  return route;
}

function loadMapsLibrary() {
  if (mapsLibraryPromise) return mapsLibraryPromise;
  const key = localStorage.getItem("ott.googleKey");
  if (!key) return Promise.reject(new Error("Add a restricted Google Maps JavaScript API key in Settings first."));
  mapsLibraryPromise = new Promise((resolve, reject) => {
    if (window.google?.maps?.importLibrary) {
      window.google.maps.importLibrary("routes").then(resolve, reject);
      return;
    }
    const script = document.createElement("script");
    const url = new URL("https://maps.googleapis.com/maps/api/js");
    url.searchParams.set("key", key);
    url.searchParams.set("v", "weekly");
    url.searchParams.set("loading", "async");
    url.searchParams.set("callback", "ottMapsReady");

    let finished = false;
    const timer = setTimeout(() => finish(new Error("Google Maps did not finish loading. Close and reopen Travel Time to try again.")), 20000);

    function finish(error, library) {
      if (finished) return;
      finished = true;
      clearTimeout(timer);
      delete window.ottMapsReady;
      delete window.gm_authFailure;
      script.onerror = null;
      if (error) {
        script.remove();
        reject(error);
      } else {
        resolve(library);
      }
    }

    window.ottMapsReady = async () => {
      try {
        const library = await window.google.maps.importLibrary("routes");
        finish(null, library);
      } catch (error) {
        finish(error);
      }
    };
    window.gm_authFailure = () => finish(new Error("Google Maps rejected the key. Check that the key is active and allows the add-in website."));
    script.onerror = () => finish(new Error("Outlook could not download Google Maps. Check your connection and reopen Travel Time."));
    script.src = url.toString();
    script.async = true;
    document.head.append(script);
  });
  return mapsLibraryPromise;
}

async function reserveRouteElement() {
  if (!navigator.locks?.request) {
    throw new RouteUsageError("This Outlook window cannot safely track route usage.");
  }

  try {
    await navigator.locks.request("outlook-travel-time-route-usage", () => {
      const date = new Date().toISOString();
      const dayKey = `ott.usage.day.${date.slice(0, 10)}`;
      const monthKey = `ott.usage.month.${date.slice(0, 7)}`;
      const dayCount = readUsageCount(dayKey);
      const monthCount = readUsageCount(monthKey);
      if (dayCount >= DAILY_ELEMENT_LIMIT) {
        throw new RouteUsageError("This add-in has reached its 10 route-element daily limit. Try again tomorrow.");
      }
      if (monthCount >= MONTHLY_ELEMENT_LIMIT) {
        throw new RouteUsageError("This add-in has reached its 5,000 route-element monthly limit.");
      }

      localStorage.setItem(dayKey, String(dayCount + 1));
      localStorage.setItem(monthKey, String(monthCount + 1));
    });
  } catch (error) {
    if (error instanceof RouteUsageError) throw error;
    throw new RouteUsageError("This Outlook window could not save route usage. Routing has stopped.");
  }
}

function readUsageCount(key) {
  const saved = localStorage.getItem(key);
  if (saved === null) return 0;
  const count = Number(saved);
  if (!/^\d+$/.test(saved) || !Number.isSafeInteger(count)) {
    throw new RouteUsageError("Saved route usage is invalid. Routing has stopped.");
  }
  return count;
}

function createGapCard(first, second) {
  const card = document.createElement("article");
  card.className = "gap-result";
  const heading = document.createElement("strong");
  heading.textContent = `${first.subject} → ${second.subject}`;
  const timing = document.createElement("p");
  timing.textContent = `${formatDate(first.end)} to ${formatDate(second.start)}`;
  card.append(heading, timing);
  return card;
}

function appendGapDetails(card, travel, outcome) {
  const travelLine = document.createElement("p");
  travelLine.textContent = travel;
  card.append(travelLine);
  if (outcome) {
    const outcomeLine = document.createElement("p");
    outcomeLine.textContent = outcome;
    card.append(outcomeLine);
  }
}

function readItemField(field) {
  if (field == null) return Promise.resolve("");
  if (typeof field === "string" || field instanceof Date) return Promise.resolve(field);
  if (typeof field.getAsync === "function") {
    return new Promise((resolve, reject) => {
      field.getAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(result.error || new Error("Outlook field read failed"));
      });
    });
  }
  return Promise.resolve(field.value ?? field);
}

async function graphError(response) {
  let detail = "";
  try {
    const body = await response.json();
    detail = body.error?.message || "";
  } catch (_) { /* Keep the generic response below. */ }
  if (response.status === 403) return "Microsoft Graph denied calendar access. Your work administrator may need to approve Calendars.ReadBasic.";
  return detail || `Microsoft Graph request failed (${response.status}).`;
}

function humanizeError(error) {
  if (error instanceof Error) return error.message;
  return "The request failed. Check Settings and try again.";
}

function formatDate(value) {
  if (!value) return "—";
  const date = value instanceof Date ? value : toDate(value);
  return date ? date.toLocaleString() : String(value);
}

function toDate(value) {
  if (!value) return null;
  const date = value instanceof Date ? value : new Date(value);
  return Number.isNaN(date.getTime()) ? null : date;
}

function parseUtcDateTime(value) {
  if (!value) return null;
  const text = String(value);
  const hasZone = /(?:Z|[+-]\d{2}:\d{2})$/i.test(text);
  return toDate(hasZone ? text : `${text}Z`);
}

function formatDuration(milliseconds) {
  const minutes = Math.max(1, Math.round(milliseconds / 60000));
  if (minutes < 60) return `${minutes} min`;
  const hours = Math.floor(minutes / 60);
  const remainder = minutes % 60;
  return remainder ? `${hours} hr ${remainder} min` : `${hours} hr`;
}

function formatDistance(meters) {
  return meters >= 1000 ? `${(meters / 1000).toFixed(1)} km` : `${Math.round(meters)} m`;
}

function setText(id, value) {
  const element = document.getElementById(id);
  if (element) element.textContent = value == null ? "" : String(value);
}

function setStatus(id, message) {
  setText(id, message);
}
