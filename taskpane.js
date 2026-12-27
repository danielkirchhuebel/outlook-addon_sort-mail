"use strict";
// Speichert die Einordnung als Kategorie an der Mail selbst. Es gibt keinen Server und keinen Netzwerkaufruf.
// Format: "Lernen JJJJ-MM-TT | Ziel | Gilt für | Warum"
const PREFIX = "Lernen ";
const MAX_LENGTH = 255; // Grenze von Outlook für Kategorienamen
let view = 0; // zählt Mailwechsel, damit alte Antworten nicht bei der neuen Mail erscheinen
const $ = (id) => document.getElementById(id);
const field = (name) => document.querySelector(`input[name="${name}"]:checked`)?.value;

const call = (target, method, ...args) =>
  new Promise((resolve, reject) =>
    target[method](...args, (r) => (r.status === "succeeded" ? resolve(r.value) : reject(r.error))));

function buildLabel(target, scope, why, date = new Date()) {
  const pad = (n) => String(n).padStart(2, "0");
  const day = `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
  // Komma und Semikolon trennen in Outlook Kategorien, "|" trennt unsere Felder.
  const clean = why.replace(/[,;|]/g, " ").replace(/\s+/g, " ").trim();
  return [PREFIX + day, target, scope, clean].filter(Boolean).join(" | ").slice(0, MAX_LENGTH).trim();
}

function setStatus(text, kind = "") {
  $("status").textContent = text;
  $("status").className = kind;
}

const readNames = async (item) => ((await call(item.categories, "getAsync")) || []).map((c) => c.displayName);

function showNames(names) {
  const note = names.find((n) => n.startsWith(PREFIX));
  const tags = names.filter((n) => !n.startsWith(PREFIX));
  $("current").textContent = note ? `Gemerkt: ${note.slice(PREFIX.length)}` : tags.length ? `Tag bisher: ${tags.join(", ")}` : "Noch kein Tag";
}

async function showItem() {
  const item = Office.context.mailbox.item;
  const mine = ++view;
  $("form").reset();
  setStatus("");
  $("save").disabled = true;
  $("subject").textContent = item ? item.subject || "(ohne Betreff)" : "Keine Mail geöffnet";
  $("current").textContent = "";
  if (!item) return;
  try {
    const names = await readNames(item);
    if (view === mine) showNames(names);
  } catch (e) {
    if (view === mine) setStatus(`Tags nicht lesbar: ${e.message}`, "err");
  }
}

async function save(event) {
  event.preventDefault();
  const { mailbox } = Office.context;
  const item = mailbox.item; // festhalten, falls während des Speicherns die Mail wechselt
  const target = field("target");
  if (!item || !target) return;
  const label = buildLabel(target, field("scope"), $("why").value);
  const mine = view;
  const stillOpen = () => view === mine;
  $("save").disabled = true;
  setStatus("Speichert …");
  try {
    const old = (await readNames(item)).filter((n) => n.startsWith(PREFIX) && n !== label);
    try {
      // Outlook lässt nur Kategorien zu, die in der Kategorienliste des Postfachs stehen.
      await call(mailbox.masterCategories, "addAsync", [{ displayName: label, color: "None" }]);
    } catch (e) {
      if (e.name !== "DuplicateCategory") throw e;
    }
    await call(item.categories, "addAsync", [label]);
    if (old.length) await call(item.categories, "removeAsync", old);
    const names = await readNames(item);
    if (!names.includes(label)) throw new Error("Outlook hat die Notiz nicht übernommen.");
    if (stillOpen()) {
      showNames(names);
      setStatus("Gemerkt.", "ok");
    }
  } catch (e) {
    if (stillOpen()) setStatus(`Nicht gespeichert: ${e.message}`, "err");
  } finally {
    if (stillOpen()) $("save").disabled = !field("target");
  }
}

Office.onReady(() => {
  $("form").addEventListener("submit", save);
  $("form").addEventListener("change", () => { $("save").disabled = !field("target"); });
  $("chips").addEventListener("click", (e) => {
    if (e.target.matches(".chip")) $("why").value = e.target.textContent;
  });
  // Bei angeheftetem Bereich: beim Wechsel der Mail neu laden.
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, showItem);
  showItem();
});
