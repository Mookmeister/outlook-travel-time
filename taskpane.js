/* global Office */

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) {
    setStatus("Open this pane from an Outlook appointment.");
    return;
  }

  const item = Office.context.mailbox.item;
  if (!item) {
    setStatus("Select or open an appointment to view its details.");
    return;
  }

  Promise.all([
    readItemField(item.subject),
    readItemField(item.location),
    readItemField(item.start),
    readItemField(item.end)
  ]).then(([subject, location, start, end]) => {
    setText("subject", subject || "Untitled appointment");
    setText("location", location || "No location set");
    setText("start", formatDate(start));
    setText("end", formatDate(end));
    setInputValue("destination", location || "");
    setStatus("A travel-time provider has not been connected yet.");
  }).catch((error) => {
    console.error("Unable to read appointment details", error);
    setStatus("Outlook could not provide the appointment details.");
  });
});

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

function formatDate(value) {
  if (!value) return "—";
  const date = value instanceof Date ? value : new Date(value);
  return Number.isNaN(date.getTime()) ? String(value) : date.toLocaleString();
}

function setText(id, value) {
  const element = document.getElementById(id);
  if (element) element.textContent = value == null ? "" : String(value);
}

function setInputValue(id, value) {
  const element = document.getElementById(id);
  if (element instanceof HTMLInputElement) element.value = value;
}

function setStatus(message) {
  setText("estimate-status", message);
}
