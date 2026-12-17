import { TICKET_STATUSES, DEFAULT_NEW_STATUS, COMPLETION_METHODS, STUDIO_STATUSES, SHOW_STUDIO, SALESPEOPLE, JACKET_SIZE_SUGGESTIONS, TROUSER_SIZE_SUGGESTIONS, SHIRT_SIZE_SUGGESTIONS } from "./config.js";
import * as auth from "./google-auth.js";
import { chooseDriveFolder, uploadFileToDrive, updateFileInDrive, trashDriveFile } from "./drive.js";
import {
  getOrCreateLedger, appendTicketRow, updateTicketRecord, listTickets, updateTicketStatus, deleteTicketRow, getNextTicketNumber,
  getOrCreateStudioTab, appendStudioEntry, listStudioEntries, updateStudioStatus, updateStudioEntry, markStudioConverted, deleteStudioEntry,
} from "./sheets.js";
import { buildDocxBlob } from "./docx.js";

const STORAGE_KEY = "alterationsTicketStateV2";

const ICONS = {
  print: '<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5.5 7V3.5h9V7"/><rect x="3.5" y="7" width="13" height="6.5" rx="1"/><path d="M5.5 12.5V16.5h9V12.5"/></svg>',
  edit: '<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M13.5 3.5l3 3L7 16H4v-3L13.5 3.5z"/></svg>',
  delete: '<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4.5 6h11"/><path d="M8 6V4.3a1 1 0 0 1 1-1h2a1 1 0 0 1 1 1V6"/><path d="M6 6l.6 9a1 1 0 0 0 1 1h4.8a1 1 0 0 0 1-1L14 6"/></svg>',
  notes: '<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="4" y="3" width="12" height="14" rx="1.2"/><path d="M7 7.5h6M7 10.5h6M7 13.5h3.5"/></svg>',
  convert: '<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3.5" y="3.5" width="13" height="13" rx="2"/><path d="M6.5 10h6.5M10 6.5l3.5 3.5-3.5 3.5"/></svg>',
  duplicate: '<svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="7" y="7" width="9.5" height="9.5" rx="1.3"/><path d="M13 7V4.8a1.3 1.3 0 0 0-1.3-1.3H4.3A1.3 1.3 0 0 0 3 4.8v7.4A1.3 1.3 0 0 0 4.3 13.5H7"/></svg>',
};

/* ------------------------------- DOM refs -------------------------------- */
const el = (id) => document.getElementById(id);

const customerNameInput = el("customerName");
const tailorInput = el("tailor");
const salespersonInput = el("salesperson");
const ticketNotesInput = el("ticketNotes");
const dueDateInput = el("dueDate");
let dueDateHiddenInput = null;
let dueDateDisplayInput = null;

const garmentItemsEl = el("garmentItemsList");
const addJacketBtn = el("addJacketBtn");
const addTrouserBtn = el("addTrouserBtn");
const addShirtBtn = el("addShirtBtn");

const printArea = el("printArea");
const saveStatus = el("saveStatus");
const appShell = el("appShell");
const authGate = el("authGate");
const authLoginBtn = el("authLoginBtn");
const authStatus = el("authStatus");
const signOutBtn = el("signOutBtn");
const accountEmail = el("accountEmail");
const driveSaveBtn = el("driveSaveBtn");
const newTicketBtn = el("newTicketBtn");
const unsavedModal = el("unsavedModal");
const unsavedMessage = el("unsavedMessage");
const toastEl = el("toast");
const editingBanner = el("editingBanner");
const editingBannerText = el("editingBannerText");
const editingBannerExit = el("editingBannerExit");

const driveFolderDom = {
  modal: el("driveFolderModal"),
  path: el("driveFolderPath"),
  search: el("driveFolderSearch"),
  list: el("driveFolderList"),
  upBtn: el("driveFolderUpBtn"),
  cancelBtn: el("driveFolderCancelBtn"),
  chooseBtn: el("driveFolderChooseBtn"),
  newFolderInput: el("driveFolderNewName"),
  newFolderBtn: el("driveFolderCreateBtn"),
  newFolderToggle: el("driveFolderNewToggleBtn"),
  createWrap: el("driveFolderCreate"),
};


const studioEditModal = el("studioEditModal");
const studioEditClientName = el("studioEditClientName");
const studioEditGarmentDescription = el("studioEditGarmentDescription");
const studioEditArrivalDate = el("studioEditArrivalDate");
const studioEditSalesperson = el("studioEditSalesperson");

// Fill every Salesperson dropdown from SALESPEOPLE in config.js, so adding
// a name there is the only edit needed.
for (const select of [salespersonInput, el("studioSalesperson"), studioEditSalesperson]) {
  if (!select) continue;
  for (const name of SALESPEOPLE) {
    const opt = document.createElement("option");
    opt.value = name;
    opt.textContent = name;
    select.appendChild(opt);
  }
}
const studioEditCancelBtn = el("studioEditCancelBtn");
const studioEditSaveBtn = el("studioEditSaveBtn");

const navNewTicket = el("nav-newTicket");
const navTicketLog = el("nav-ticketLog");
const navStudio = el("nav-studio");
const viewNewTicket = el("view-newTicket");
const viewTicketLog = el("view-ticketLog");
const viewStudio = el("view-studio");

const ticketSearch = el("ticketSearch");
const statusFilterEls = {
  wrap: el("statusFilterWrap"), btn: el("statusFilterBtn"), panel: el("statusFilterPanel"),
  options: el("statusFilterOptions"), allBtn: el("statusFilterAll"), noneBtn: el("statusFilterNone"),
};
const salespersonFilterEls = {
  wrap: el("salespersonFilterWrap"), btn: el("salespersonFilterBtn"), panel: el("salespersonFilterPanel"),
  options: el("salespersonFilterOptions"), allBtn: el("salespersonFilterAll"), noneBtn: el("salespersonFilterNone"),
};
const ticketRushFilter = el("ticketRushFilter");
const showCompletedFilter = el("showCompletedFilter");
const clearFiltersBtn = el("clearFiltersBtn");
const refreshTicketsBtn = el("refreshTicketsBtn");
const ticketLogStatus = el("ticketLogStatus");
const ticketLogBody = el("ticketLogBody");
const logStats = el("logStats");

let garmentItems = [];
let uidCounter = 1;
let collapsedItemIds = new Set(); // items the user has collapsed to a summary line
let ticketCache = [];
let editingTicket = null; // { id, rowNumber, driveFileId, customerName } when reopened from the log
let convertingStudioRowNumber = null; // studio row a new ticket originated from, marked converted only once actually saved
let blankSig = ""; // what an empty form looks like, so we can tell when there is something worth saving
let savedSig = ""; // what the form looked like when it was last loaded or saved
let currentView = "newTicket";
let rushSelected = false; // Rush is chosen by staff (the Rush button), never inferred from a date
let ticketDate = ""; // creation date (YYYY-MM-DD) of the ticket being edited; "" = a new ticket, which is dated today

function setEditingTicket(ticket) {
  editingTicket = ticket;
  if (ticket) {
    editingBanner.hidden = false;
    editingBannerText.textContent = `Editing existing ticket for ${ticket.customerName || "this client"} — saving will update it, not create a new one.`;
    driveSaveBtn.textContent = "✂ Update Ticket";
  } else {
    editingBanner.hidden = true;
    driveSaveBtn.textContent = "✂ Save Ticket";
  }
}

editingBannerExit.addEventListener("click", () => startNewTicket());

/* -------------------------------- helpers -------------------------------- */
function escapeHtml(text) {
  return String(text)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function createEmptyItem(garmentType = "jacket") {
  return {
    _uid: uidCounter++,
    garmentType,
    sizeDescription: "", adjustments: "",
    halfBack: 0, halfWaist: 0, reduceChest: 0, shortenBody: 0, sleeves: 0, sleeveRight: 0, sleeveLeft: 0, sleeveWidth: 0, sleevePitch: "", tightenCollar: 0, lowerCollar: 0, buttons: "", buttonStyle: "",
    trouserWaist: 0, trouserSeat: 0, trouserThigh: 0, trouserKnee: 0, trouserLegOpening: 0, trouserInseam: 0,
    trouserTotalLength: "", trouserCuff: "",
    shirtSleeve: 0, shirtSleeveRight: 0, shirtSleeveLeft: 0, shirtReduceChest: 0, shirtBody: 0, shirtSlimBody: 0,
  };
}

function isNegativeOnlyField(field) {
  return ["reduceChest", "shirtReduceChest", "tightenCollar", "lowerCollar", "shirtSleeve", "shirtSleeveRight", "shirtSleeveLeft", "shirtBody", "shirtSlimBody"].includes(field);
}

function normalizeNegativeOnlyValue(value) {
  return Math.min(0, Number(value) || 0);
}

function hasGarmentData(item) {
  const measurementFields = ["halfBack", "halfWaist", "reduceChest", "shortenBody", "sleeves", "sleeveRight", "sleeveLeft", "sleeveWidth", "tightenCollar", "lowerCollar",
    "trouserWaist", "trouserSeat", "trouserThigh", "trouserKnee", "trouserLegOpening", "trouserInseam",
    "shirtSleeve", "shirtSleeveRight", "shirtSleeveLeft", "shirtReduceChest", "shirtBody", "shirtSlimBody"];
  const hasMeasurements = measurementFields.some((field) => {
    const value = isNegativeOnlyField(field) ? normalizeNegativeOnlyValue(item?.[field]) : Number(item?.[field]) || 0;
    return value !== 0;
  });
  return Boolean(
    (item?.sizeDescription || "").trim() || (item?.adjustments || "").trim() ||
    (item?.buttons || "").trim() || (item?.buttonStyle || "").trim() || (item?.sleevePitch || "").trim() || (item?.trouserTotalLength || "").trim() || (item?.trouserCuff || "").trim() ||
    hasMeasurements,
  );
}

function formatSignedQuarter(value) {
  const numeric = Number(value) || 0;
  if (numeric === 0) return "0";
  const formatted = Number.isInteger(Math.abs(numeric)) ? `${Math.abs(numeric)}` : Math.abs(numeric).toFixed(1);
  return `${numeric > 0 ? "+ " : "– "}${formatted}`;
}

function formatFileBaseName(name) {
  const normalized = String(name || "ticket").trim().replace(/[^a-z0-9]+/gi, " ").replace(/\s+/g, " ").trim();
  if (!normalized) return "Ticket";
  return normalized.split(" ").map((part) => (part ? part[0].toUpperCase() + part.slice(1).toLowerCase() : part)).join(" ");
}

function formatFileTime(date = new Date()) {
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  return `${hours}${minutes}`;
}

function normalizeTrouserCuff(value) {
  const cuff = String(value || "").trim();
  if (cuff === "1 3/4 in Cuff" || cuff === '1 3/4" Cuff') return "4.5 cm Cuff";
  if (cuff === "2 in Cuff" || cuff === '2" Cuff') return "5 cm Cuff";
  return cuff;
}


function buildOptions(options, selectedValue) {
  const base = '<option value="">Select</option>';
  const values = options.map((value) => {
    const selected = selectedValue === value ? " selected" : "";
    const label = value === "custom" ? "Custom" : value;
    return `<option value="${value}"${selected}>${label}</option>`;
  }).join("");
  return `${base}${values}`;
}

function buildOptionsFromPairs(options, selectedValue) {
  const base = '<option value="">Select</option>';
  const values = options.map(({ value, label }) => {
    const selected = selectedValue === value ? " selected" : "";
    return `<option value="${value}"${selected}>${label}</option>`;
  }).join("");
  return `${base}${values}`;
}

function buildButtonsOptions(selectedValue) { return buildOptions(["1", "2", "3", "4"], selectedValue); }

/* ---------------------------- measurement rows ---------------------------- */
function stepperRow(uid, field, labelText, item, { disablePlus = false } = {}) {
  const value = formatSignedQuarter(item?.[field] || 0);
  const plusDisabled = disablePlus && normalizeNegativeOnlyValue(item?.[field]) >= 0 ? "disabled" : "";
  return `
    <div class="measurement-row">
      <label for="${field}-${uid}">${labelText}</label>
      <div class="stepper" id="${field}-${uid}">
        <button type="button" class="stepper-btn" data-action="step" data-uid="${uid}" data-field="${field}" data-dir="-1">-</button>
        <input class="stepper-value-input" type="text" inputmode="decimal" value="${value}" data-action="clear-value" data-uid="${uid}" data-field="${field}" />
        <button type="button" class="stepper-btn" data-action="step" data-uid="${uid}" data-field="${field}" data-dir="1" ${plusDisabled}>+</button>
      </div>
    </div>`;
}

function renderJacketMeasurements(item) {
  const uid = item._uid;
  return `
    <div class="measurement-controls">
      ${stepperRow(uid, "halfBack", "1/2 Back", item)}
      ${stepperRow(uid, "halfWaist", "1/2 Waist", item)}
      ${stepperRow(uid, "reduceChest", "Reduce Chest", item, { disablePlus: true })}
      ${stepperRow(uid, "shortenBody", "Body Length", item)}
      ${stepperRow(uid, "sleeveRight", "Right Sleeve Length", item)}
      ${stepperRow(uid, "sleeveLeft", "Left Sleeve Length", item)}
      ${stepperRow(uid, "sleeveWidth", "Sleeve Width", item)}
      <div class="measurement-row">
        <label id="sleevePitchLabel-${uid}">Sleeve Pitch</label>
        <div class="stepper">
          <div class="segmented-toggle" role="group" aria-labelledby="sleevePitchLabel-${uid}">
            <button type="button" class="segmented-toggle-btn${item.sleevePitch === "Back" ? " is-active" : ""}" data-action="set-sleeve-pitch" data-uid="${uid}" data-sleeve-pitch="Back">Back</button>
            <button type="button" class="segmented-toggle-btn${item.sleevePitch === "Forward" ? " is-active" : ""}" data-action="set-sleeve-pitch" data-uid="${uid}" data-sleeve-pitch="Forward">Forward</button>
          </div>
        </div>
      </div>
      ${stepperRow(uid, "tightenCollar", "Tighten Collar", item, { disablePlus: true })}
      ${stepperRow(uid, "lowerCollar", "Lower Collar", item, { disablePlus: true })}
      <div class="measurement-row">
        <label for="buttons-${uid}">Sleeve Buttons</label>
        <div class="stepper">
          <select id="buttons-${uid}" class="button-select" data-uid="${uid}" data-field="buttons">
            ${buildButtonsOptions(item?.buttons || "")}
          </select>
        </div>
      </div>
      <div class="measurement-row">
        <label id="buttonStyleLabel-${uid}">Button Style</label>
        <div class="stepper">
          <div class="segmented-toggle" role="group" aria-labelledby="buttonStyleLabel-${uid}">
            <button type="button" class="segmented-toggle-btn${item.buttonStyle === "Working" ? " is-active" : ""}" data-action="set-button-style" data-uid="${uid}" data-button-style="Working">Working</button>
            <button type="button" class="segmented-toggle-btn${item.buttonStyle === "Tacked" ? " is-active" : ""}" data-action="set-button-style" data-uid="${uid}" data-button-style="Tacked">Tacked</button>
          </div>
        </div>
      </div>
    </div>`;
}

function renderTrouserMeasurements(item) {
  const uid = item._uid;
  return `
    <div class="measurement-controls">
      ${stepperRow(uid, "trouserWaist", "Waist", item)}
      ${stepperRow(uid, "trouserSeat", "Seat", item)}
      ${stepperRow(uid, "trouserThigh", "1/2 Thigh", item)}
      ${stepperRow(uid, "trouserKnee", "1/2 Knee", item)}
      ${stepperRow(uid, "trouserLegOpening", "1/2 Leg Opening", item)}
      ${stepperRow(uid, "trouserInseam", "Inseam", item)}
      <div class="measurement-row">
        <label for="totalLength-${uid}">Total Inseam</label>
        <div class="stepper">
          <input id="totalLength-${uid}" class="button-select" type="text" data-uid="${uid}" data-field="trouserTotalLength" value="${escapeHtml(item.trouserTotalLength || "")}" />
        </div>
      </div>
      <div class="measurement-row">
        <label for="cuff-${uid}">Cuff Style</label>
        <div class="stepper">
          <select id="cuff-${uid}" class="button-select" data-uid="${uid}" data-field="trouserCuff">
            ${buildOptionsFromPairs([
              { value: "No Cuff", label: "No Cuff" },
              { value: "4 cm Cuff", label: "4 cm Cuff" },
              { value: "4.5 cm Cuff", label: "4.5 cm Cuff" },
              { value: "5 cm Cuff", label: "5 cm Cuff" },
            ], normalizeTrouserCuff(item?.trouserCuff))}
          </select>
        </div>
      </div>
    </div>`;
}

function renderShirtMeasurements(item) {
  const uid = item._uid;
  return `
    <div class="measurement-controls">
      ${stepperRow(uid, "shirtSleeveRight", "Right Sleeve Length", item, { disablePlus: true })}
      ${stepperRow(uid, "shirtSleeveLeft", "Left Sleeve Length", item, { disablePlus: true })}
      ${stepperRow(uid, "shirtReduceChest", "Reduce Chest", item, { disablePlus: true })}
      ${stepperRow(uid, "shirtBody", "Body Length", item, { disablePlus: true })}
      ${stepperRow(uid, "shirtSlimBody", "Slim Body", item, { disablePlus: true })}
    </div>`;
}

// Same line handling as formatMultiline, but without bullets (used for the
// ticket-wide notes, which read as plain text under the top block).
function formatPlainLines(text) {
  return String(text).split("\n").map((line) => line.trim()).filter(Boolean).map((line) => escapeHtml(line)).join("<br>");
}

// Timestamps show hours and minutes only ("12/9/2026, 6:00 PM"); the stored value keeps its seconds.
function shortTime(value) {
  return String(value || "").replace(/(\d{1,2}:\d{2}):\d{2}/, "$1");
}

function formatMultiline(text) {
  const lines = String(text).split("\n").map((line) => line.trim()).filter(Boolean);
  if (!lines.length) return "";
  return lines.map((line) => `• ${escapeHtml(line)}`).join("<br>");
}

const GARMENT_TYPE_LABELS = { jacket: "Jacket", trouser: "Trouser", shirt: "Shirt" };
const SIZE_DESCRIPTION_PLACEHOLDERS = {
  jacket: "e.g. 40 Brown Tweed Jacket",
  trouser: "e.g. 33 White Denim",
  shirt: "e.g. 15 Blue Oxford",
};
const SIZE_SUGGESTION_SEEDS = { jacket: JACKET_SIZE_SUGGESTIONS, trouser: TROUSER_SIZE_SUGGESTIONS, shirt: SHIRT_SIZE_SUGGESTIONS };
const SIZE_DATALIST_IDS = { jacket: "jacketSizeSuggestions", trouser: "trouserSizeSuggestions", shirt: "shirtSizeSuggestions" };

// Blends the hardcoded seed list with real sizeDescription values already
// typed across saved tickets (once the Ticket Log has loaded this session)
// — starts useful on day one, gets more tailored to this shop over time.
function populateSizeDatalists() {
  const historicalByType = { jacket: new Set(), trouser: new Set(), shirt: new Set() };
  ticketCache.forEach((ticket) => {
    (ticket.formState?.garmentItems || []).forEach((item) => {
      const text = (item.sizeDescription || "").trim();
      if (text && historicalByType[item.garmentType]) historicalByType[item.garmentType].add(text);
    });
  });

  Object.entries(SIZE_DATALIST_IDS).forEach(([type, datalistId]) => {
    const datalistEl = document.getElementById(datalistId);
    if (!datalistEl) return;
    const combined = [...SIZE_SUGGESTION_SEEDS[type], ...historicalByType[type]];
    const deduped = [...new Set(combined)];
    datalistEl.innerHTML = deduped.map((value) => `<option value="${escapeHtml(value)}"></option>`).join("");
  });
}

function renderGarmentTypeBadge(item) {
  return `<div class="garment-picker garment-picker-locked"><span class="garment-picker-label">${GARMENT_TYPE_LABELS[item.garmentType] || "Garment"}</span></div>`;
}

const MOVE_UP_ICON = '<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 10l5-5 5 5"/></svg>';
const MOVE_DOWN_ICON = '<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6l5 5 5-5"/></svg>';

// Up/down arrows that change the order garments appear on the ticket.
function renderMoveButtons(item, index) {
  const first = index === 0;
  const last = index === garmentItems.length - 1;
  return `<span class="move-item-group">
    <button type="button" class="move-item-btn" data-action="move-up" data-uid="${item._uid}" aria-label="Move up" title="Move up" ${first ? "disabled" : ""}>${MOVE_UP_ICON}</button>
    <button type="button" class="move-item-btn" data-action="move-down" data-uid="${item._uid}" aria-label="Move down" title="Move down" ${last ? "disabled" : ""}>${MOVE_DOWN_ICON}</button>
  </span>`;
}

function summarizeSingleItem(item) {
  const text = (item.sizeDescription || "").trim();
  return text || "No details yet";
}

/* ------------------------------ item list UI ------------------------------ */
function renderGarmentItems() {
  if (!garmentItems.length) {
    garmentItemsEl.innerHTML = `<p class="garment-empty-state">No garments added yet — use the buttons above to add one.</p>`;
    return;
  }

  garmentItemsEl.innerHTML = garmentItems
    .map((item, index) => {
      const isCollapsed = collapsedItemIds.has(String(item._uid));
      const typeLabel = GARMENT_TYPE_LABELS[item.garmentType] || "Garment";

      if (isCollapsed) {
        return `
          <section class="repeat-item is-collapsed" data-uid="${item._uid}">
            <button type="button" class="repeat-item-summary" data-action="toggle-collapse" data-uid="${item._uid}" aria-label="Open ${typeLabel}">
              <span class="repeat-item-summary-text">
                <span class="repeat-item-summary-type">${typeLabel}</span>
                <span class="repeat-item-summary-detail">${escapeHtml(summarizeSingleItem(item))}</span>
              </span>
            </button>
            <button type="button" class="repeat-item-open" data-action="toggle-collapse" data-uid="${item._uid}" aria-label="Open ${typeLabel}" title="Open"><svg viewBox="0 0 16 16" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 3l5 5-5 5"/></svg></button>
          </section>`;
      }

      const measurementBlock = item.garmentType === "jacket" ? renderJacketMeasurements(item)
        : item.garmentType === "trouser" ? renderTrouserMeasurements(item)
        : renderShirtMeasurements(item);

      return `
        <section class="repeat-item" data-uid="${item._uid}">
          <div class="repeat-item-header">
            ${renderGarmentTypeBadge(item)}
            <div class="repeat-item-header-actions">
              ${renderMoveButtons(item, index)}
              <button type="button" class="link-action-btn" data-action="toggle-collapse" data-uid="${item._uid}">Collapse</button>
              <button type="button" class="remove-item-btn remove-item-far" data-action="remove" data-uid="${item._uid}">Remove</button>
            </div>
          </div>
          <div class="garment-field size-desc-row">
            <label for="sizeDescription-${item._uid}">Garment Size &amp; Description <span class="required-mark" aria-hidden="true">*</span></label>
            <input id="sizeDescription-${item._uid}" type="text" placeholder="${SIZE_DESCRIPTION_PLACEHOLDERS[item.garmentType] || "e.g. Size and description"}" list="${SIZE_DATALIST_IDS[item.garmentType] || ""}" data-uid="${item._uid}" data-field="sizeDescription" required value="${escapeHtml(item.sizeDescription)}" />
          </div>
          ${measurementBlock}
          <label for="adjustments-${item._uid}">Additional Notes</label>
          <textarea id="adjustments-${item._uid}" rows="3" data-uid="${item._uid}" data-field="adjustments">${escapeHtml(item.adjustments)}</textarea>
        </section>`;
    })
    .join("");
}

function handleDynamicInput(event) {
  const target = event.target;
  if (!target?.dataset) return;
  const { field, uid, action } = target.dataset;
  if (!field || uid === undefined) return;
  const item = garmentItems.find((it) => String(it._uid) === uid);
  if (!item) return;

  if (action === "clear-value") {
    if (event.type !== "change") return; // let typing happen freely; only commit once the field is done being edited (blur)
    const rawValue = target.value.trim();
    if (!rawValue) {
      item[field] = 0;
    } else {
      const parsed = parseFloat(rawValue.replace(/[^\d.+-]/g, ""));
      if (Number.isFinite(parsed)) {
        const rounded = Math.round(parsed * 2) / 2; // snap to the same 0.5 increments the +/- buttons use
        item[field] = isNegativeOnlyField(field) ? normalizeNegativeOnlyValue(rounded) : rounded;
      }
      // if it doesn't parse as a number at all, fall through and just
      // re-render — this naturally resets the field back to its last
      // valid value instead of silently accepting garbage input.
    }
    renderGarmentItems();
    onInputChange();
    return;
  }

  item[field] = target.value;
  if (field === "sizeDescription" && target.value.trim()) target.classList.remove("field-invalid");
  onInputChange();
}

function handleDynamicClick(event) {
  const target = event.target.closest("[data-action]");
  if (!target?.dataset) return;
  const { action, uid } = target.dataset;
  if (!action || uid === undefined) return;

  if (action === "toggle-collapse") {
    if (collapsedItemIds.has(uid)) collapsedItemIds.delete(uid);
    else collapsedItemIds.add(uid);
    renderGarmentItems();
    return;
  }

  if (action === "move-up" || action === "move-down") {
    const index = garmentItems.findIndex((it) => String(it._uid) === uid);
    const swapWith = action === "move-up" ? index - 1 : index + 1;
    if (index < 0 || swapWith < 0 || swapWith >= garmentItems.length) return;
    [garmentItems[index], garmentItems[swapWith]] = [garmentItems[swapWith], garmentItems[index]];
    renderGarmentItems();
    onInputChange();
    // Keep keyboard focus on the arrow that was just used (or its partner when the piece hit the top/bottom).
    const same = garmentItemsEl.querySelector(`[data-action="${action}"][data-uid="${uid}"]`);
    const other = garmentItemsEl.querySelector(`[data-action="${action === "move-up" ? "move-down" : "move-up"}"][data-uid="${uid}"]`);
    const focusTarget = same && !same.disabled ? same : other;
    if (focusTarget) {
      focusTarget.focus({ preventScroll: true });
      focusTarget.scrollIntoView({ block: "nearest", behavior: "smooth" });
    }
    return;
  }

  if (action === "set-button-style") {
    const item = garmentItems.find((it) => String(it._uid) === uid);
    if (!item) return;
    const value = target.dataset.buttonStyle;
    item.buttonStyle = item.buttonStyle === value ? "" : value; // click active option again to clear
    renderGarmentItems();
    onInputChange();
    return;
  }

  if (action === "set-sleeve-pitch") {
    const item = garmentItems.find((it) => String(it._uid) === uid);
    if (!item) return;
    const value = target.dataset.sleevePitch;
    item.sleevePitch = item.sleevePitch === value ? "" : value; // click active option again to clear
    renderGarmentItems();
    onInputChange();
    return;
  }

  if (action === "step") {
    const field = target.dataset.field;
    const dir = Number(target.dataset.dir);
    if (!field || Number.isNaN(dir)) return;
    const item = garmentItems.find((it) => String(it._uid) === uid);
    if (!item) return;
    const current = Number(item[field]) || 0;
    const next = Math.round((current + dir * 0.5) * 2) / 2;
    item[field] = isNegativeOnlyField(field) ? normalizeNegativeOnlyValue(next) : next;
    renderGarmentItems();
    onInputChange();
    return;
  }

  if (action === "remove") {
    const doomed = garmentItems.find((it) => String(it._uid) === uid);
    const doomedLabel = (doomed && GARMENT_TYPE_LABELS[doomed.garmentType]) || "garment";
    if (!window.confirm(`Remove this ${doomedLabel.toLowerCase()} from the ticket?`)) return;
    garmentItems = garmentItems.filter((it) => String(it._uid) !== uid);
    collapsedItemIds.delete(uid);
    renderGarmentItems();
    onInputChange();
  }
}

/* ------------------------------- misc form fns ------------------------------ */
function getBalanceDueValue() {
  const selected = document.querySelector('input[name="balanceDue"]:checked');
  return selected ? selected.value : "";
}

function normalizeBalanceValue(value) {
  if (value === "Yes") return "Due";
  if (value === "No") return "Paid";
  return value === "Paid" || value === "Due" ? value : "";
}

function formatBalanceDisplay(value) {
  const balance = normalizeBalanceValue(value);
  return balance ? `Balance ${balance}` : "";
}

function getTailorDisplayName() {
  return tailorInput.value || "";
}

function formatDueDate(dateValue) {
  if (!dateValue) return "";
  return new Date(`${dateValue}T00:00:00`).toLocaleDateString();
}

function toISODate(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

// A sheet "Created At" string (or any date-ish value) -> YYYY-MM-DD, or "".
function isoDateFromValue(value) {
  if (!value) return "";
  const d = new Date(value);
  return Number.isNaN(d.getTime()) ? "" : toISODate(d);
}

// The ticket's creation date: the original date when editing a saved ticket,
// otherwise today. It's display-only; staff can't change it.
function getTicketDateISO() { return ticketDate || toISODate(new Date()); }

// Rush is an explicit choice now. Tickets saved before that carry only the
// sheet's stored Rush flag, which is kept exactly as saved.
function resolveRushFlag(state, storedRush) {
  return typeof state.rush === "boolean" ? state.rush : !!storedRush;
}

function getDueDateValue() { return dueDateHiddenInput ? dueDateHiddenInput.value : dueDateInput.value; }

function setDueDateValue(value) {
  if (dueDateHiddenInput) { dueDateHiddenInput.value = value || ""; updateDueDateDisplay(); return; }
  dueDateInput.value = value || "";
}

const rushToggle = el("rushToggle");
const dueDateField = el("dueDateField");

// Keeps the Rush button, the Due Date field and its earliest allowed date in step with rushSelected.
function syncRushUI() {
  rushToggle.setAttribute("aria-pressed", rushSelected ? "true" : "false");
  rushToggle.classList.toggle("is-on", rushSelected);
  dueDateField.hidden = !rushSelected;
  dueDateInput.min = getTicketDateISO();
}

function setRush(on, { openPicker = false } = {}) {
  rushSelected = on;
  if (!on) setDueDateValue("");
  syncRushUI();
  if (on && openPicker) {
    // The field was hidden a moment ago. Opening the picker in the same instant makes the
    // browser anchor it to the top-left of the page, so wait until the field has been laid out.
    const input = dueDateHiddenInput || dueDateInput;
    void input.offsetHeight;
    requestAnimationFrame(() => requestAnimationFrame(() => {
      if (!rushSelected) return;
      try { input.showPicker(); } catch (err) { input.focus(); }
    }));
  }
}

rushToggle.addEventListener("click", () => {
  setRush(!rushSelected, { openPicker: true });
  onInputChange();
});

function updateDueDateDisplay() {
  if (!dueDateDisplayInput) return;
  const value = dueDateHiddenInput ? dueDateHiddenInput.value : "";
  dueDateDisplayInput.value = value ? new Date(`${value}T00:00:00`).toLocaleDateString() : "";
}

/* ---------------------------- ticket data builder --------------------------- */
// Verb pairs per measurement, used to phrase the printed/on-screen output
// as a sentence (e.g. "Let out 1/2 Back + 2 cm") instead of a bare
// "Label: value" line. Fields with only a "negative" entry are the
// minus-only fields — their phrasing doesn't change with direction.
const JACKET_ADJUSTMENT_VERBS = {
  halfBack: { positive: "Let out 1/2 Back", negative: "Take in 1/2 Back" },
  halfWaist: { positive: "Let out 1/2 Waist", negative: "Take in 1/2 Waist" },
  reduceChest: { negative: "Reduce Chest" },
  shortenBody: { positive: "Lengthen Body", negative: "Shorten Body" },
  sleeves: { positive: "Lengthen Sleeve", negative: "Shorten Sleeve" }, // legacy tickets saved before the left/right split
  sleeveRight: { positive: "Lengthen Right Sleeve", negative: "Shorten Right Sleeve" },
  sleeveLeft: { positive: "Lengthen Left Sleeve", negative: "Shorten Left Sleeve" },
  // Not explicitly specified — inferred to match the Back/Waist "let
  // out / take in" circumference pattern. Flag if this should read
  // differently.
  sleeveWidth: { positive: "Let out Sleeve Width", negative: "Take in Sleeve Width" },
  tightenCollar: { negative: "Tighten Collar" },
  lowerCollar: { negative: "Lower Collar" },
};

const TROUSER_ADJUSTMENT_VERBS = {
  trouserWaist: { positive: "Let out Waist", negative: "Take in Waist" },
  trouserSeat: { positive: "Let out Seat", negative: "Take in Seat" },
  trouserThigh: { positive: "Let out 1/2 Thigh", negative: "Take in 1/2 Thigh" },
  trouserKnee: { positive: "Let out 1/2 Knee", negative: "Take in 1/2 Knee" },
  trouserLegOpening: { positive: "Let out 1/2 Leg Opening", negative: "Take in 1/2 Leg Opening" },
  trouserInseam: { positive: "Lengthen Inseam", negative: "Shorten Inseam" },
};

const SHIRT_ADJUSTMENT_VERBS = {
  shirtSleeve: { negative: "Shorten Sleeve" }, // legacy tickets saved before the left/right split
  shirtSleeveRight: { negative: "Shorten Right Sleeve" },
  shirtSleeveLeft: { negative: "Shorten Left Sleeve" },
  shirtReduceChest: { negative: "Reduce Chest" },
  shirtBody: { negative: "Shorten Body" },
  shirtSlimBody: { negative: "Take in Body" },
};

// Turns a raw +/- value into a full sentence, e.g. "Let out 1/2 Back + 2
// cm" — keeps the +/- notation (per request) rather than dropping it now
// that the verb already implies direction.
function describeAdjustment(verbs, value) {
  const numeric = Number(value) || 0;
  if (!numeric) return null;
  const phrase = numeric > 0 ? verbs.positive || verbs.negative : verbs.negative || verbs.positive;
  if (!phrase) return null;
  return `${phrase} ${formatSignedQuarter(numeric)} cm`;
}

function buildGarmentSections(items = garmentItems) {
  const sections = [];
  const filled = items.filter(hasGarmentData);

  const buildJacketSection = (entry, label) => {
    const adjustments = [];
    const addAdjustment = (verbs, value) => {
      const line = describeAdjustment(verbs, value);
      if (line) adjustments.push(line);
    };
    addAdjustment(JACKET_ADJUSTMENT_VERBS.halfBack, entry.halfBack);
    addAdjustment(JACKET_ADJUSTMENT_VERBS.halfWaist, entry.halfWaist);
    addAdjustment(JACKET_ADJUSTMENT_VERBS.reduceChest, normalizeNegativeOnlyValue(entry.reduceChest));
    addAdjustment(JACKET_ADJUSTMENT_VERBS.shortenBody, entry.shortenBody);
    addAdjustment(JACKET_ADJUSTMENT_VERBS.sleeves, entry.sleeves);
    addAdjustment(JACKET_ADJUSTMENT_VERBS.sleeveRight, entry.sleeveRight);
    addAdjustment(JACKET_ADJUSTMENT_VERBS.sleeveLeft, entry.sleeveLeft);
    addAdjustment(JACKET_ADJUSTMENT_VERBS.sleeveWidth, entry.sleeveWidth);
    if (entry.sleevePitch === "Forward" || entry.sleevePitch === "Back") adjustments.push(`Pitch Sleeve ${entry.sleevePitch}`);
    addAdjustment(JACKET_ADJUSTMENT_VERBS.tightenCollar, normalizeNegativeOnlyValue(entry.tightenCollar));
    addAdjustment(JACKET_ADJUSTMENT_VERBS.lowerCollar, normalizeNegativeOnlyValue(entry.lowerCollar));

    const attributes = [];
    const buttonParts = [(entry.buttons || "").trim(), (entry.buttonStyle || "").trim()].filter(Boolean);
    if (buttonParts.length) attributes.push({ label: "Sleeve Buttons", value: buttonParts.join(", ") });

    return { label, adjustments, attributes, notes: (entry.adjustments || "").trim() };
  };

  const buildTrouserSection = (entry, label) => {
    const adjustments = [];
    const addAdjustment = (verbs, value) => {
      const line = describeAdjustment(verbs, value);
      if (line) adjustments.push(line);
    };
    addAdjustment(TROUSER_ADJUSTMENT_VERBS.trouserWaist, entry.trouserWaist);
    addAdjustment(TROUSER_ADJUSTMENT_VERBS.trouserSeat, entry.trouserSeat);
    addAdjustment(TROUSER_ADJUSTMENT_VERBS.trouserThigh, entry.trouserThigh);
    addAdjustment(TROUSER_ADJUSTMENT_VERBS.trouserKnee, entry.trouserKnee);
    addAdjustment(TROUSER_ADJUSTMENT_VERBS.trouserLegOpening, entry.trouserLegOpening);
    addAdjustment(TROUSER_ADJUSTMENT_VERBS.trouserInseam, entry.trouserInseam);

    const attributes = [];
    if ((entry.trouserTotalLength || "").trim()) attributes.push({ label: "Total Inseam", value: `${entry.trouserTotalLength} cm` });
    if ((entry.trouserCuff || "").trim()) {
      const cuffLabel = normalizeTrouserCuff(entry.trouserCuff).replace(/\s*Cuff\b/i, "").trim();
      attributes.push({ label: "Cuff Style", value: cuffLabel });
    }

    return { label, adjustments, attributes, notes: (entry.adjustments || "").trim() };
  };

  const buildShirtSection = (entry, label) => {
    const adjustments = [];
    const addAdjustment = (verbs, value) => {
      const line = describeAdjustment(verbs, value);
      if (line) adjustments.push(line);
    };
    addAdjustment(SHIRT_ADJUSTMENT_VERBS.shirtSleeve, normalizeNegativeOnlyValue(entry.shirtSleeve));
    addAdjustment(SHIRT_ADJUSTMENT_VERBS.shirtSleeveRight, normalizeNegativeOnlyValue(entry.shirtSleeveRight));
    addAdjustment(SHIRT_ADJUSTMENT_VERBS.shirtSleeveLeft, normalizeNegativeOnlyValue(entry.shirtSleeveLeft));
    addAdjustment(SHIRT_ADJUSTMENT_VERBS.shirtReduceChest, normalizeNegativeOnlyValue(entry.shirtReduceChest));
    addAdjustment(SHIRT_ADJUSTMENT_VERBS.shirtBody, normalizeNegativeOnlyValue(entry.shirtBody));
    addAdjustment(SHIRT_ADJUSTMENT_VERBS.shirtSlimBody, normalizeNegativeOnlyValue(entry.shirtSlimBody));

    return { label, adjustments, attributes: [], notes: (entry.adjustments || "").trim() };
  };

  // Sections follow the order of the garments in the form, so staff control the order
  // on the ticket (for example Jacket, Trouser for each suit) with the move arrows.
  filled.forEach((entry) => {
    const typeLabel = GARMENT_TYPE_LABELS[entry.garmentType];
    const builder = entry.garmentType === "jacket" ? buildJacketSection : entry.garmentType === "trouser" ? buildTrouserSection : buildShirtSection;
    const description = (entry.sizeDescription || "").trim();
    const label = description ? `${typeLabel} - ${description}` : typeLabel;
    sections.push(builder(entry, label));
  });

  return sections;
}

function renderGarmentSectionsHtml(garmentSections) {
  return garmentSections.map((section) => {
    const adjustmentHtml = section.adjustments.map((line) => `<p class="adjustment-line">${escapeHtml(line)}</p>`).join("");
    const attributeHtml = section.attributes.map((a) => `<p class="adjustment-line">${escapeHtml(a.label)}: ${escapeHtml(a.value)}</p>`).join("");
    // Additional notes read as the next lines of alterations: no "Notes:" label and no bullet.
    const noteLines = String(section.notes || "").split("\n").map((line) => line.trim()).filter(Boolean);
    const notesHtml = noteLines.map((line) => `<p class="adjustment-line">${escapeHtml(line)}</p>`).join("");
    return `<section class="garment-output-block"><p><strong>${escapeHtml(section.label)}</strong></p>${adjustmentHtml}${attributeHtml}${notesHtml}</section>`;
  }).join("");
}

function renderTicketMarkup(ticketData) {
  const sectionHtml = renderGarmentSectionsHtml(ticketData.garmentSections);

  return `
    <p class="doc-title">J. Mueser</p>
    <p class="doc-subtitle">Alterations Ticket</p>
    <div class="ticket-hero">
      <p class="hero-client-name">${escapeHtml(ticketData.customerName)}</p>
      ${ticketData.ticketDate ? `<p class="hero-line"><span class="hero-label">Created On</span>${escapeHtml(ticketData.ticketDate)}</p>` : ""}
      ${ticketData.rush ? `<div class="hero-due-row">
        ${ticketData.dueDate ? `<p class="hero-line"><span class="hero-label">Due Date</span>${escapeHtml(ticketData.dueDate)}</p>` : ""}
        <span class="rush-box">RUSH</span>
      </div>` : ""}
      <div class="hero-people-row">
        <p class="hero-line"><span class="hero-label">Tailor</span>${escapeHtml(ticketData.tailor)}</p>
        <p class="hero-line"><span class="hero-label">Salesperson</span>${escapeHtml(ticketData.salesperson)}</p>
      </div>
      ${ticketData.ticketNotes ? `<div class="hero-notes"><span class="hero-label">Notes</span><p class="hero-notes-text">${formatPlainLines(ticketData.ticketNotes)}</p></div>` : ""}
    </div>
    ${sectionHtml}
    <div class="output-footer">
      ${ticketData.balanceDisplay ? `<p class="ticket-detail"><strong>${escapeHtml(ticketData.balanceDisplay)}</strong></p>` : ""}
    </div>
  `;
}

function renderOutput() {
  printArea.innerHTML = renderTicketMarkup(buildTicketData());
}

function buildTicketData() {
  const now = new Date();
  return {
    customerName: customerNameInput.value.trim(),
    tailor: getTailorDisplayName(),
    salesperson: salespersonInput.value,
    ticketNotes: ticketNotesInput.value.trim(),
    ticketDate: formatDueDate(getTicketDateISO()),
    dueDate: rushSelected ? formatDueDate(getDueDateValue()) : "",
    rush: rushSelected,
    balanceDisplay: formatBalanceDisplay(getBalanceDueValue()),
    createdDisplay: now.toLocaleString(),
    createdAt: now.toISOString(),
    garmentSections: buildGarmentSections(),
  };
}

// Same shape as buildTicketData(), but sourced from a saved ticket's
// formState instead of the live form — used to Print straight
// from the Ticket Log without touching what's currently in New Ticket.
// Reads garment data from a saved formState, handling both the current flat
// shape and the older {jackets, trousers, shirts} shape from before the
// single-list redesign — so historical tickets keep working unmodified.
// Every item gets a freshly generated uid, since any uid saved in old data
// could collide with this session's counter.
// Older saved tickets (from before Size and Description were merged into
// one field) still have separate item.size / item.description values.
// Combine them into sizeDescription so those tickets display correctly.
function migrateSizeDescription(item) {
  if (item.sizeDescription) return item;
  const combined = [item.size, item.description].map((v) => (v || "").trim()).filter(Boolean).join(" ");
  return combined ? { ...item, sizeDescription: combined } : item;
}

// Tickets saved before the left/right split stored one sleeve value.
// Carry it onto both sleeves so reopening/editing shows it in the new fields.
function migrateSleeves(item) {
  const next = { ...item };
  if (Number(next.sleeves) && !Number(next.sleeveRight) && !Number(next.sleeveLeft)) {
    next.sleeveRight = next.sleeves;
    next.sleeveLeft = next.sleeves;
    next.sleeves = 0;
  }
  if (typeof next.sleevePitch === "number") {
    next.sleevePitch = next.sleevePitch > 0 ? "Forward" : next.sleevePitch < 0 ? "Back" : "";
  }
  if (Number(next.shirtSleeve) && !Number(next.shirtSleeveRight) && !Number(next.shirtSleeveLeft)) {
    next.shirtSleeveRight = next.shirtSleeve;
    next.shirtSleeveLeft = next.shirtSleeve;
    next.shirtSleeve = 0;
  }
  return next;
}

function normalizeGarmentItems(state) {
  let items;
  if (Array.isArray(state.garmentItems) && state.garmentItems.length) {
    items = state.garmentItems.map((item) => ({ ...createEmptyItem(item.garmentType || "jacket"), ...item }));
  } else {
    items = [
      ...(state.jackets || []).map((item) => ({ ...createEmptyItem("jacket"), ...item, garmentType: "jacket" })),
      ...(state.trousers || []).map((item) => ({ ...createEmptyItem("trouser"), ...item, garmentType: "trouser" })),
      ...(state.shirts || []).map((item) => ({ ...createEmptyItem("shirt"), ...item, garmentType: "shirt" })),
    ];
  }
  items = items.map((item) => ({ ...migrateSleeves(migrateSizeDescription(item)), _uid: uidCounter++ }));
  return items;
}

function buildTicketDataFromState(state, storedRush, createdAtFallback) {
  const now = new Date();
  const rush = resolveRushFlag(state, storedRush);
  return {
    customerName: (state.customerName || "").trim(),
    tailor: state.tailor || "",
    salesperson: state.salesperson || "",
    ticketNotes: (state.ticketNotes || "").trim(),
    ticketDate: formatDueDate(state.ticketDate || isoDateFromValue(createdAtFallback)),
    dueDate: rush ? formatDueDate(state.dueDate || "") : "",
    rush,
    balanceDisplay: formatBalanceDisplay(state.balanceDue),
    createdDisplay: now.toLocaleString(),
    createdAt: now.toISOString(),
    garmentSections: buildGarmentSections(normalizeGarmentItems(state)),
  };
}

/* --------------------------------- storage --------------------------------- */
function buildState(savedAt = new Date().toISOString()) {
  return {
    customerName: customerNameInput.value,
    tailor: tailorInput.value,
    salesperson: salespersonInput.value,
    ticketDate: getTicketDateISO(),
    rush: rushSelected,
    dueDate: rushSelected ? getDueDateValue() : "",
    balanceDue: getBalanceDueValue(),
    ticketNotes: ticketNotesInput.value,
    garmentItems,
    savedAt,
  };
}

function saveToStorage() {
  // The draft remembers which ticket is being edited, so a page refresh or re-sign-in
  // can't turn "Update Ticket" into a brand-new (duplicate) ticket.
  const state = {
    ...buildState(),
    editing: editingTicket
      ? { id: editingTicket.id || null, rowNumber: editingTicket.rowNumber, driveFileId: editingTicket.driveFileId || "", driveLink: editingTicket.driveLink || "", customerName: editingTicket.customerName || "" }
      : null,
  };
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  saveStatus.textContent = `Autosaved at ${new Date(state.savedAt).toLocaleTimeString([], { hour: "numeric", minute: "2-digit" })}`;
}

// editCreatedAt is passed only when reopening a saved ticket, so it keeps
// its original date; anything else (drafts, duplicates) is a new ticket.
function applyState(parsed, storedRush, editCreatedAt) {
  rushSelected = resolveRushFlag(parsed, storedRush);
  ticketDate = editCreatedAt === undefined ? "" : (parsed.ticketDate || isoDateFromValue(editCreatedAt));
  customerNameInput.value = parsed.customerName || "";
  tailorInput.value = parsed.tailor || "";
  salespersonInput.value = parsed.salesperson || "";
  setDueDateValue(rushSelected ? (parsed.dueDate || "") : "");
  syncRushUI();
  ticketNotesInput.value = parsed.ticketNotes || "";

  garmentItems = normalizeGarmentItems(parsed);

  // Reopening a ticket with existing garments starts collapsed for a quick
  // scan; a brand-new blank item (nothing to summarize) stays expanded.
  collapsedItemIds = new Set(garmentItems.filter(hasGarmentData).map((item) => String(item._uid)));
  renderGarmentItems();

  const balanceDue = normalizeBalanceValue(parsed.balanceDue);
  const selectedBalance = document.querySelector('input[name="balanceDue"]:checked');
  if (selectedBalance) selectedBalance.checked = false;
  if (balanceDue) {
    const target = document.querySelector(`input[name="balanceDue"][value="${balanceDue}"]`);
    if (target) target.checked = true;
  }

  renderOutput();
}

function loadFromStorage() {
  const stored = localStorage.getItem(STORAGE_KEY);
  if (!stored) {
    garmentItems = [];
    renderGarmentItems();
    renderOutput();
    return;
  }
  try {
    const parsed = JSON.parse(stored);
    const resumedEdit = parsed.editing && (parsed.editing.id || parsed.editing.driveFileId || parsed.editing.rowNumber) ? parsed.editing : null;
    applyState(parsed, undefined, resumedEdit ? (parsed.ticketDate || "") : undefined);
    if (resumedEdit) setEditingTicket(resumedEdit);
    if (parsed.savedAt) saveStatus.textContent = `Last saved ${new Date(parsed.savedAt).toLocaleString([], { year: "numeric", month: "numeric", day: "numeric", hour: "numeric", minute: "2-digit" })}`;
  } catch {
    localStorage.removeItem(STORAGE_KEY);
    garmentItems = [];
    renderGarmentItems();
    renderOutput();
  }
}

let saveTimer;
function onInputChange() {
  renderOutput();
  clearTimeout(saveTimer);
  saveTimer = setTimeout(saveToStorage, 350);
}

function validateBeforePrint() {
  const missing = [];
  if (!customerNameInput.value.trim()) missing.push("Name");
  if (!tailorInput.value.trim()) missing.push("Tailor");
  if (!salespersonInput.value.trim()) missing.push("Salesperson");
  if (rushSelected) {
    const due = getDueDateValue().trim();
    if (!due) missing.push("Due Date (required for Rush)");
    else if (due < getTicketDateISO()) missing.push("Due Date (can't be before the ticket date)");
  }
  // Every garment tile that's been added needs a Size & Description.
  const counts = {};
  garmentItems.forEach((item) => {
    const label = GARMENT_TYPE_LABELS[item.garmentType] || "Garment";
    counts[label] = (counts[label] || 0) + 1;
    if (!(item.sizeDescription || "").trim()) missing.push(`Garment Size & Description (${label} ${counts[label]})`);
  });
  return missing;
}

// Opens the first garment tile that's missing its Size & Description and
// puts the cursor there, so the fix is one click after the alert.
function revealFirstIncompleteGarment() {
  const target = garmentItems.find((item) => !(item.sizeDescription || "").trim());
  if (!target) return;
  collapsedItemIds.delete(String(target._uid));
  renderGarmentItems();
  const field = document.getElementById(`sizeDescription-${target._uid}`);
  if (field) {
    field.classList.add("field-invalid");
    field.scrollIntoView({ behavior: "smooth", block: "center" });
    field.focus();
  }
}

function clearAllFields() {
  clearTimeout(saveTimer);
  setEditingTicket(null);
  convertingStudioRowNumber = null;
  customerNameInput.value = "";
  tailorInput.value = "";
  salespersonInput.value = "";
  ticketNotesInput.value = "";
  setDueDateValue("");
  rushSelected = false;
  ticketDate = "";
  syncRushUI();
  const selectedBalance = document.querySelector('input[name="balanceDue"]:checked');
  if (selectedBalance) selectedBalance.checked = false;

  garmentItems = [];
  collapsedItemIds = new Set();
  renderGarmentItems();
  localStorage.removeItem(STORAGE_KEY);
  saveStatus.textContent = "Not saved yet";
  renderOutput();
  savedSig = stateSig();
}


/* ------------------------- unsaved-ticket protection ------------------------- */
function stateSig() {
  const state = buildState();
  delete state.savedAt;
  delete state.ticketDate; // a new ticket is dated "today", which must not look like an edit
  return JSON.stringify(state);
}

function isDirty() {
  return stateSig() !== savedSig;
}

function showToast(message) {
  toastEl.textContent = message;
  toastEl.hidden = false;
  toastEl.classList.add("is-visible");
  clearTimeout(showToast.timer);
  showToast.timer = setTimeout(() => {
    toastEl.classList.remove("is-visible");
    toastEl.hidden = true;
  }, 4500);
}

let unsavedResolver = null;
function askUnsavedChoice() {
  const name = customerNameInput.value.trim();
  unsavedMessage.textContent = editingTicket
    ? `You have unsaved changes to ${name ? `${name}'s` : "this"} ticket.`
    : name ? `${name}'s ticket hasn't been saved yet.` : "This ticket hasn't been saved yet.";
  unsavedModal.hidden = false;
  const saveButton = unsavedModal.querySelector('[data-choice="save"]');
  saveButton.textContent = editingTicket ? "Update Ticket" : "Save Ticket";
  saveButton.focus();
  return new Promise((resolve) => { unsavedResolver = resolve; });
}
function closeUnsavedModal(choice) {
  if (!unsavedResolver) return;
  const resolve = unsavedResolver;
  unsavedResolver = null;
  unsavedModal.hidden = true;
  resolve(choice);
}
unsavedModal.addEventListener("click", (event) => {
  if (event.target === unsavedModal) { closeUnsavedModal("cancel"); return; }
  const button = event.target.closest("[data-choice]");
  if (button) closeUnsavedModal(button.dataset.choice);
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !unsavedModal.hidden) closeUnsavedModal("cancel");
});

// True when it's fine to move on from the ticket form: nothing to lose, or the
// person chose to save or discard. False means "stay and keep editing".
async function resolveUnsavedTicket() {
  if (!unsavedModal.hidden) return false;
  if (!isDirty()) {
    if (editingTicket || convertingStudioRowNumber !== null) clearAllFields(); // never leave a half-open edit behind
    return true;
  }
  const choice = await askUnsavedChoice();
  if (choice === "discard") { clearAllFields(); return true; }
  if (choice === "save") return await performSave();
  return false;
}

async function requestView(view) {
  if (currentView === "newTicket" && view !== "newTicket") {
    if (!(await resolveUnsavedTicket())) return;
  }
  setView(view);
}

async function startNewTicket() {
  if (!(await resolveUnsavedTicket())) return;
  if (stateSig() !== blankSig || editingTicket) clearAllFields();
  setView("newTicket");
  customerNameInput.focus();
}
newTicketBtn.addEventListener("click", startNewTicket);

window.addEventListener("beforeunload", (event) => {
  if (isDirty()) { event.preventDefault(); event.returnValue = ""; }
});

/* ----------------------------------- auth ---------------------------------- */
async function updateAuthGate() {
  const isSignedIn = auth.hasValidSession();

  authGate.hidden = isSignedIn;
  appShell.hidden = !isSignedIn;
  const rememberedEmail = auth.getSessionEmail();
  authStatus.textContent = isSignedIn
    ? "Signed in with Google."
    : rememberedEmail
      ? `Welcome back — your session timed out. Tap Sign in to continue as ${rememberedEmail}.`
      : "J.Mueser accounts only.";
  accountEmail.textContent = isSignedIn ? auth.getSessionEmail() : "";
  if (isSignedIn) refreshTicketLog();
}

authLoginBtn.addEventListener("click", async () => {
  authStatus.textContent = "Opening Google sign-in…";
  try {
    await auth.signIn(""); // no forced consent screen — Google only asks if it actually needs to
    updateAuthGate();
  } catch (err) {
    authStatus.textContent = err.message;
  }
});

// Renew an expiring Google session during ordinary clicks and keypresses
// (the only moments the browser allows Google's sign-in popup to open).
function renewSessionOnActivity() {
  const refresh = auth.refreshIfExpiringSoon();
  if (refresh && !authGate.hidden) {
    refresh.then((ok) => { if (ok) updateAuthGate(); });
  }
}
document.addEventListener("pointerdown", renewSessionOnActivity, { passive: true });
document.addEventListener("keydown", renewSessionOnActivity, { passive: true });

signOutBtn.addEventListener("click", () => {
  auth.signOut();
  updateAuthGate();
  saveStatus.textContent = "Signed out of Google";
});

/* --------------------------------- view nav --------------------------------- */
function setView(view) {
  if (view === "studio" && !SHOW_STUDIO) view = "newTicket";
  currentView = view;
  const tabs = [
    { key: "newTicket", nav: navNewTicket, viewEl: viewNewTicket },
    { key: "ticketLog", nav: navTicketLog, viewEl: viewTicketLog },
    { key: "studio", nav: navStudio, viewEl: viewStudio },
  ];
  tabs.forEach(({ key, nav, viewEl }) => {
    const isActive = key === view;
    nav.classList.toggle("is-active", isActive);
    nav.setAttribute("aria-selected", isActive ? "true" : "false");
    viewEl.classList.toggle("is-active", isActive);
  });
  if (view === "ticketLog") refreshTicketLog();
  if (view === "studio") refreshStudioLog();
}

navNewTicket.addEventListener("click", () => requestView("newTicket"));
navTicketLog.addEventListener("click", () => requestView("ticketLog"));
navStudio.addEventListener("click", () => requestView("studio"));
if (!SHOW_STUDIO) {
  navStudio.hidden = true;
  viewStudio.hidden = true;
}

/* -------------------------------- ticket log --------------------------------- */
function createMultiSelectFilter({ wrap, btn, panel, options, allBtn, noneBtn }, values, allLabel, onChange) {
  let selected = new Set();

  const updateLabel = () => {
    if (selected.size === 0 || selected.size === values.length) btn.textContent = allLabel;
    else if (selected.size === 1) btn.textContent = [...selected][0];
    else btn.textContent = `${selected.size} selected`;
  };

  options.innerHTML = values
    .map(
      (value) => `
      <label class="filter-multiselect-option">
        <input type="checkbox" value="${escapeHtml(value)}" />
        <span>${escapeHtml(value)}</span>
      </label>`,
    )
    .join("");

  btn.addEventListener("click", () => {
    panel.hidden = !panel.hidden;
  });

  document.addEventListener("click", (event) => {
    if (!wrap.contains(event.target)) panel.hidden = true;
  });

  options.addEventListener("change", (event) => {
    const checkbox = event.target.closest('input[type="checkbox"]');
    if (!checkbox) return;
    if (checkbox.checked) selected.add(checkbox.value);
    else selected.delete(checkbox.value);
    updateLabel();
    onChange();
  });

  allBtn.addEventListener("click", () => {
    selected = new Set(values);
    options.querySelectorAll('input[type="checkbox"]').forEach((cb) => { cb.checked = true; });
    updateLabel();
    onChange();
  });

  noneBtn.addEventListener("click", () => {
    selected = new Set();
    options.querySelectorAll('input[type="checkbox"]').forEach((cb) => { cb.checked = false; });
    updateLabel();
    onChange();
  });

  updateLabel();
  return {
    matches: (value) => selected.size === 0 || selected.has(value),
    reset: () => {
      selected = new Set();
      options.querySelectorAll('input[type="checkbox"]').forEach((cb) => { cb.checked = false; });
      updateLabel();
    },
  };
}

const statusFilter = createMultiSelectFilter(statusFilterEls, TICKET_STATUSES.filter((s) => s !== "Completed"), "Status", () => renderTicketLog());
const salespersonFilter = createMultiSelectFilter(salespersonFilterEls, SALESPEOPLE, "Salesperson", () => renderTicketLog());

// Summarizes what's on a ticket (e.g. "Jacket ×2, Trouser") straight from
// its saved formState — no separate sheet column needed since the full
// garment data is already stored there.
function summarizeGarments(formState) {
  if (!formState) return "—";
  const items = normalizeGarmentItems(formState).filter(hasGarmentData);
  const counts = [
    ["Jacket", items.filter((item) => item.garmentType === "jacket").length],
    ["Trouser", items.filter((item) => item.garmentType === "trouser").length],
    ["Shirt", items.filter((item) => item.garmentType === "shirt").length],
  ];
  const parts = counts.filter(([, count]) => count > 0).map(([label, count]) => (count > 1 ? `${label} ×${count}` : label));
  return parts.length ? parts.join(", ") : "—";
}

let ticketSort = { column: null, direction: "asc" }; // null column = default: newest added first

function compareDates(aStr, bStr) {
  const aTime = aStr ? new Date(aStr).getTime() : NaN;
  const bTime = bStr ? new Date(bStr).getTime() : NaN;
  const aValid = !Number.isNaN(aTime);
  const bValid = !Number.isNaN(bTime);
  if (!aValid && !bValid) return 0;
  if (!aValid) return 1; // blank/unparseable dates sort last
  if (!bValid) return -1;
  return aTime - bTime;
}

function compareTickets(a, b, column) {
  if (column === "client") return (a.customerName || "").localeCompare(b.customerName || "");
  if (column === "date") return compareDates(a.createdAt, b.createdAt);
  if (column === "statusDate") return compareDates(a.statusDate, b.statusDate);
  if (column === "ticketNumber") {
    const aNum = parseInt(a.ticketNumber, 10);
    const bNum = parseInt(b.ticketNumber, 10);
    const aValid = Number.isFinite(aNum);
    const bValid = Number.isFinite(bNum);
    if (!aValid && !bValid) return 0;
    if (!aValid) return 1; // unnumbered (pre-feature) tickets sort last
    if (!bValid) return -1;
    return aNum - bNum;
  }
  return 0;
}

const SORT_INDICATOR_IDS = {
  client: "sortIndicatorClient", date: "sortIndicatorDate", statusDate: "sortIndicatorStatusDate",
};

function updateSortIndicators() {
  Object.entries(SORT_INDICATOR_IDS).forEach(([column, id]) => {
    const indicatorEl = document.getElementById(id);
    if (!indicatorEl) return;
    indicatorEl.textContent = ticketSort.column === column ? (ticketSort.direction === "asc" ? " ▲" : " ▼") : "";
  });
}

function handleSortClick(column) {
  // Click cycle: ascending -> descending -> back to default (newest added
  // first), so there's always a clear way back to "how it normally looks."
  if (ticketSort.column !== column) {
    ticketSort = { column, direction: "asc" };
  } else if (ticketSort.direction === "asc") {
    ticketSort = { column, direction: "desc" };
  } else {
    ticketSort = { column: null, direction: "asc" };
  }
  updateSortIndicators();
  renderTicketLog();
}

el("sortByClientBtn").addEventListener("click", () => handleSortClick("client"));
el("sortByDateBtn").addEventListener("click", () => handleSortClick("date"));
el("sortByStatusDateBtn").addEventListener("click", () => handleSortClick("statusDate"));

function updateTicketLogStats() {
  const activeTickets = ticketCache.filter((t) => t.status !== "Completed");
  const openCount = activeTickets.filter((t) => t.status === "Open" || String(t.status || "").startsWith("In Progress")).length;
  const rushCount = activeTickets.filter((t) => t.rush).length;
  logStats.innerHTML = `<strong>${activeTickets.length}</strong> tickets · <span class="stat-amber">${openCount} open</span> · <span class="stat-red">${rushCount} rush</span>`;
}

function hasBalanceDue(ticket) {
  return /due/i.test(String(ticket.balance || ""));
}

/* ------------------------------ ticket detail popup ------------------------------ */
const ticketDetailModal = el("ticketDetailModal");
const ticketDetailTitle = el("ticketDetailTitle");
const ticketDetailBody = el("ticketDetailBody");
const ticketDetailActions = el("ticketDetailActions");

function closeTicketDetail() { ticketDetailModal.hidden = true; }

function formatCreatedDate(value) {
  const d = new Date(value);
  return Number.isNaN(d.getTime()) ? (value || "—") : d.toLocaleDateString();
}

// Newest change first. Older tickets that never recorded a history show their current status only.
function renderStatusHistoryHtml(ticket) {
  const recorded = Array.isArray(ticket.statusHistory) && ticket.statusHistory.length;
  const entries = recorded ? ticket.statusHistory : (ticket.status ? [{ status: ticket.status, at: ticket.statusDate }] : []);
  if (!entries.length) return "";
  const items = entries.slice().reverse().map((entry) => `
    <li><span class="hist-status">${escapeHtml(entry.status || "—")}${entry.method ? ` · ${escapeHtml(entry.method)}` : ""}</span><span class="hist-when">${escapeHtml(shortTime(entry.at))}</span></li>`).join("");
  return `<div class="status-history"><span class="hero-label">Status History</span><ul class="status-history-list">${items}</ul></div>`;
}

function openTicketDetail(rowNumber) {
  const ticket = ticketCache.find((t) => t.rowNumber === rowNumber);
  if (!ticket) return;
  const hasForm = ticket.formState && Object.keys(ticket.formState).length;
  const data = hasForm ? buildTicketDataFromState(ticket.formState, ticket.rush, ticket.createdAt) : null;

  ticketDetailTitle.innerHTML = `${ticket.ticketNumber ? `<span class="ticket-detail-number">#${escapeHtml(String(ticket.ticketNumber))}</span>` : ""}${escapeHtml(ticket.customerName || "Ticket")}`;

  const fact = (label, value) => `<div class="ticket-fact"><span class="hero-label">${label}</span><span class="ticket-fact-value">${value}</span></div>`;
  const balanceText = (ticket.balance || "").replace(/^Balance\s+/i, "");
  ticketDetailBody.innerHTML = `
    <div class="ticket-facts">
      ${fact("Created On", escapeHtml(formatCreatedDate(ticket.createdAt)))}
      ${ticket.rush
        ? fact("Due Date", `${escapeHtml(ticket.dueDate || "—")} <span class="rush-box rush-box-sm">RUSH</span>`)
        : fact(ticket.dueDate ? "Previous due date" : "Due Date", escapeHtml(ticket.dueDate || "—"))}
      ${fact("Status", `${escapeHtml(ticket.status || "—")}${ticket.status === "Completed" && ticket.completionMethod ? ` · ${escapeHtml(ticket.completionMethod)}` : ""}<span class="ticket-fact-sub">${escapeHtml(shortTime(ticket.statusDate))}</span>`)}
      ${fact("Salesperson", escapeHtml(ticket.salesperson || "—"))}
      ${fact("Tailor", escapeHtml(ticket.tailor || "—"))}
      ${fact("Balance", balanceText ? `<span class="${hasBalanceDue(ticket) ? "balance-due-text" : ""}">${escapeHtml(balanceText)}</span>` : "—")}
    </div>
    ${data && data.ticketNotes ? `<div class="hero-notes ticket-detail-notes"><span class="hero-label">Notes</span><p class="hero-notes-text">${formatPlainLines(data.ticketNotes)}</p></div>` : ""}
    ${data ? `<div class="output ticket-detail-output">${renderGarmentSectionsHtml(data.garmentSections)}</div>` : `<p class="log-status">This older ticket has no stored form details.</p>`}
    ${renderStatusHistoryHtml(ticket)}
  `;

  const driveLink = ticket.driveLink ? `<a class="btn-ghost ticket-detail-btn" href="${escapeHtml(ticket.driveLink)}" target="_blank" rel="noopener">Open in Drive</a>` : "";
  ticketDetailActions.innerHTML = `
    <button type="button" class="btn-ghost ticket-detail-btn print-btn" data-row="${ticket.rowNumber}">Print</button>
    <button type="button" class="btn-ghost ticket-detail-btn edit-btn" data-row="${ticket.rowNumber}">Edit</button>
    <button type="button" class="btn-ghost ticket-detail-btn duplicate-btn" data-row="${ticket.rowNumber}">Duplicate</button>
    ${driveLink}
    <button type="button" class="btn-ghost ticket-detail-btn ticket-detail-delete delete-btn" data-row="${ticket.rowNumber}">Delete</button>
  `;
  ticketDetailModal.hidden = false;
  ticketDetailBody.scrollTop = 0;
}

ticketDetailModal.addEventListener("click", (event) => {
  if (event.target === ticketDetailModal || event.target.closest("#ticketDetailClose")) { closeTicketDetail(); return; }
  handleTicketLogClick(event);
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !ticketDetailModal.hidden) closeTicketDetail();
});

function renderTicketLog() {
  const search = ticketSearch.value.trim().toLowerCase();
  const rushOnly = ticketRushFilter.checked;
  const showCompleted = showCompletedFilter.checked;

  const filtered = ticketCache.filter((ticket) => {
    if (!showCompleted && ticket.status === "Completed") return false;
    if (search) {
      const numberQuery = search.replace(/^#/, "");
      const matchesSearch = ticket.customerName.toLowerCase().includes(search)
        || (ticket.salesperson || "").toLowerCase().includes(search)
        || (numberQuery && String(ticket.ticketNumber || "").includes(numberQuery));
      if (!matchesSearch) return false;
    }
    if (!statusFilter.matches(ticket.status)) return false;
    if (!salespersonFilter.matches(ticket.salesperson)) return false;
    if (rushOnly && !ticket.rush) return false;
    return true;
  });

  const unreadableNote = ticketCache.skippedRows
    ? ` ⚠ ${ticketCache.skippedRows} row${ticketCache.skippedRows === 1 ? "" : "s"} in the sheet don't start in column A and can't be shown — they need to be moved over.`
    : "";
  ticketLogStatus.textContent =
    (filtered.length === ticketCache.length
      ? `${ticketCache.length} ticket${ticketCache.length === 1 ? "" : "s"} logged.`
      : `Showing ${filtered.length} ticket${filtered.length === 1 ? "" : "s"} out of ${ticketCache.length} ticket${ticketCache.length === 1 ? "" : "s"} logged.`) + unreadableNote;

  if (!filtered.length) {
    ticketLogBody.innerHTML = `<tr><td colspan="7" class="log-status">No tickets match yet.</td></tr>`;
    return;
  }

  const orderedTickets = ticketSort.column
    ? filtered.slice().sort((a, b) => {
        const result = compareTickets(a, b, ticketSort.column);
        return ticketSort.direction === "desc" ? -result : result;
      })
    : filtered.slice().reverse(); // default: newest added first

  ticketLogBody.innerHTML = orderedTickets
    .map((ticket) => {
      // A ticket still carrying a retired status (Inbound, Filed, ...) keeps showing it until someone changes it.
      const retiredOption = ticket.status && !TICKET_STATUSES.includes(ticket.status)
        ? `<option value="${escapeHtml(ticket.status)}" selected>${escapeHtml(ticket.status)} (old)</option>` : "";
      const statusOptions = retiredOption + TICKET_STATUSES.map((status) => `<option value="${status}" ${status === ticket.status ? "selected" : ""}>${status}</option>`).join("");
      return `
        <tr data-row="${ticket.rowNumber}" data-ticket-id="${escapeHtml(ticket.id)}" title="Click for details">
          <td data-label="Client"><span class="cell-value client-cell">${escapeHtml(ticket.customerName)}${hasBalanceDue(ticket) ? '<span class="balance-tag">Balance Due</span>' : ""}</span></td>
          <td data-label="Garments"><span class="cell-value garments-cell">${escapeHtml(summarizeGarments(ticket.formState))}</span></td>
          <td data-label="Salesperson"><span class="cell-value">${escapeHtml(ticket.salesperson)}</span></td>
          <td data-label="Created On"><span class="cell-value"><span class="date-main">${escapeHtml(formatCreatedDate(ticket.createdAt))}</span>${ticket.rush ? `<span class="rush-line"><span class="rush-chip">RUSH</span>${ticket.dueDate ? `<span class="rush-due">Due Date ${escapeHtml(ticket.dueDate)}</span>` : ""}</span>` : ""}</span></td>
          <td data-label="Status"><span class="cell-value"><select class="status-select" data-row="${ticket.rowNumber}" data-status="${escapeHtml(ticket.status)}">${statusOptions}</select></span></td>
          <td data-label="Status Date" class="status-date-cell"><span class="cell-value">${escapeHtml(shortTime(ticket.statusDate) || "—")}</span></td>
          <td data-label="Actions" class="actions-cell">
            <span class="cell-value ticket-actions">
              <button type="button" class="icon-btn print-btn" data-row="${ticket.rowNumber}" title="Print" aria-label="Print">${ICONS.print}</button>
              <button type="button" class="icon-btn edit-btn" data-row="${ticket.rowNumber}" title="Edit" aria-label="Edit">${ICONS.edit}</button>
            </span>
          </td>
        </tr>`;
    })
    .join("");
}

async function refreshTicketLog() {
  if (!auth.hasValidSession()) {
    ticketLogStatus.textContent = "Sign in to load the ticket log.";
    return;
  }
  ticketLogStatus.textContent = "Loading tickets…";
  try {
    const token = await auth.getValidToken();
    const ledgerId = await getOrCreateLedger(token);
    ticketCache = await listTickets(token, ledgerId);
    updateTicketLogStats();
    populateSizeDatalists();

    // Row numbers shift when any row is deleted — keep an in-progress edit
    // pointed at the right row (or drop out of edit mode if it's gone).
    if (editingTicket) {
      const match = ticketCache.find(
        (t) => (editingTicket.id && t.id === editingTicket.id) || (editingTicket.driveFileId && t.driveFileId === editingTicket.driveFileId),
      );
      if (match) editingTicket.rowNumber = match.rowNumber;
      else setEditingTicket(null);
    }

    renderTicketLog();
  } catch (err) {
    ticketLogStatus.textContent = `Could not load ticket log: ${err.message}`;
  }
}

refreshTicketsBtn.addEventListener("click", refreshTicketLog);
ticketSearch.addEventListener("input", renderTicketLog);
ticketRushFilter.addEventListener("change", renderTicketLog);
showCompletedFilter.addEventListener("change", renderTicketLog);

clearFiltersBtn.addEventListener("click", () => {
  ticketSearch.value = "";
  ticketRushFilter.checked = false;
  showCompletedFilter.checked = false;
  statusFilter.reset();
  salespersonFilter.reset();
  renderTicketLog();
});

ticketLogBody.addEventListener("change", async (event) => {
  const select = event.target.closest(".status-select");
  if (!select) return;
  const rowNumber = Number(select.dataset.row);
  const ticket = ticketCache.find((item) => item.rowNumber === rowNumber);
  if (!ticket) return;
  const newStatus = select.value;
  if (newStatus === "Completed" && ticket.status !== "Completed") {
    // Ask how it is getting to the client first; the dropdown stays on the old status until they choose.
    select.value = ticket.status;
    openCompleteModal(ticket);
    return;
  }
  await applyTicketStatus(ticket, newStatus, "");
});

async function applyTicketStatus(ticket, newStatus, method) {
  const previous = { status: ticket.status, at: ticket.statusDate };
  const previousHistory = ticket.statusHistory;
  const previousMethod = ticket.completionMethod;
  try {
    const token = await auth.getValidToken();
    const ledgerId = await getOrCreateLedger(token);
    const result = await updateTicketStatus(token, ledgerId, ticket.rowNumber, newStatus, { method, previous });
    ticket.status = newStatus;
    ticket.statusDate = result.now;
    ticket.statusHistory = result.history;
    ticket.completionMethod = method;
    updateTicketLogStats();
    renderTicketLog(); // reapply active filters — e.g. drop out of view if now Completed and hidden
    ticketLogStatus.textContent = `Updated ${ticket.customerName} to ${newStatus}${method ? ` (${method})` : ""}.`;
  } catch (err) {
    ticket.status = previous.status;
    ticket.statusDate = previous.at;
    ticket.statusHistory = previousHistory;
    ticket.completionMethod = previousMethod;
    renderTicketLog();
    ticketLogStatus.textContent = `Could not update status: ${err.message}`;
  }
}

// --- "Mark as Completed" prompt: Courier / Pick Up / Ship ----------------
const completeModal = el("completeModal");
const completeClient = el("completeClient");
let completingTicket = null;
el("completeOptions").innerHTML = COMPLETION_METHODS
  .map((method) => `<button type="button" class="complete-option" data-method="${escapeHtml(method)}">${escapeHtml(method)}</button>`).join("");

function openCompleteModal(ticket) {
  completingTicket = ticket;
  completeClient.textContent = ticket.customerName || "";
  completeModal.hidden = false;
}
function closeCompleteModal() {
  completeModal.hidden = true;
  completingTicket = null;
}
completeModal.addEventListener("click", (event) => {
  if (event.target === completeModal || event.target.closest("#completeClose")) { closeCompleteModal(); return; }
  const option = event.target.closest(".complete-option");
  if (!option || !completingTicket) return;
  const ticket = completingTicket;
  closeCompleteModal();
  applyTicketStatus(ticket, "Completed", option.dataset.method);
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !completeModal.hidden) closeCompleteModal();
});

ticketLogBody.addEventListener("click", handleTicketLogClick);

async function handleTicketLogClick(event) {
  // A click on the row itself (not a button, link or the status dropdown) opens the detail popup.
  if (event.currentTarget === ticketLogBody && !event.target.closest("button, select, a, option, input, label")) {
    const row = event.target.closest("tr[data-row]");
    if (row) openTicketDetail(Number(row.dataset.row));
    return;
  }

  const editBtn = event.target.closest(".edit-btn");
  if (editBtn) {
    const rowNumber = Number(editBtn.dataset.row);
    const ticket = ticketCache.find((item) => item.rowNumber === rowNumber);
    if (!ticket || !ticket.formState || !Object.keys(ticket.formState).length) {
      ticketLogStatus.textContent = "This older ticket doesn't have editable form data.";
      return;
    }
    closeTicketDetail();
    applyState(ticket.formState, ticket.rush, ticket.createdAt || "");
    setEditingTicket({ id: ticket.id, rowNumber: ticket.rowNumber, driveFileId: ticket.driveFileId, customerName: ticket.customerName });
    savedSig = stateSig(); // loaded as-is, so it only counts as changed once someone edits it
    setView("newTicket");
    saveToStorage();
    return;
  }

  const duplicateBtn = event.target.closest(".duplicate-btn");
  if (duplicateBtn) {
    const rowNumber = Number(duplicateBtn.dataset.row);
    const ticket = ticketCache.find((item) => item.rowNumber === rowNumber);
    if (!ticket || !ticket.formState || !Object.keys(ticket.formState).length) {
      ticketLogStatus.textContent = "This older ticket doesn't have duplicable form data.";
      return;
    }
    closeTicketDetail();
    setEditingTicket(null); // a duplicate is always a brand-new ticket on save, never an update
    convertingStudioRowNumber = null;
    applyState(ticket.formState);
    setRush(false); // a new job needs its own timeline, not the original's
    ticketNotesInput.value = ""; // ticket-wide notes were about the original job
    renderOutput();
    setView("newTicket");
    saveToStorage();
    saveStatus.textContent = `Duplicated ${ticket.customerName || "ticket"}'s measurements — confirm the Due Date, then Save Ticket.`;
    return;
  }

  const printBtnEl = event.target.closest(".print-btn");
  if (printBtnEl) {
    const rowNumber = Number(printBtnEl.dataset.row);
    const ticket = ticketCache.find((item) => item.rowNumber === rowNumber);
    if (!ticket || !ticket.formState || !Object.keys(ticket.formState).length) {
      ticketLogStatus.textContent = "This older ticket doesn't have printable form data.";
      return;
    }
    closeTicketDetail();
    printArea.innerHTML = renderTicketMarkup(buildTicketDataFromState(ticket.formState, ticket.rush, ticket.createdAt));
    const restoreLivePreview = () => {
      renderOutput(); // put the live form's own preview back afterward
      window.removeEventListener("afterprint", restoreLivePreview);
    };
    window.addEventListener("afterprint", restoreLivePreview);
    window.print();
    return;
  }

  const deleteBtn = event.target.closest(".delete-btn");
  if (deleteBtn) {
    const rowNumber = Number(deleteBtn.dataset.row);
    const ticket = ticketCache.find((item) => item.rowNumber === rowNumber);
    if (!ticket) return;
    const fileNote = ticket.driveFileId
      ? "This removes it from the log and moves its .docx to Drive's trash (recoverable there for a while, not permanent)."
      : "This removes it from the log. No linked file was found to remove.";
    const confirmed = window.confirm(`Delete the ticket for ${ticket.customerName || "this client"}? ${fileNote}`);
    if (!confirmed) return;
    closeTicketDetail();

    deleteBtn.disabled = true;
    try {
      const token = await auth.getValidToken();
      const ledgerId = await getOrCreateLedger(token);
      if (ticket.driveFileId) {
        try {
          await trashDriveFile(token, ticket.driveFileId);
        } catch {
          // Row deletion still proceeds even if the file couldn't be trashed
          // (e.g. already removed, or permissions changed).
        }
      }
      await deleteTicketRow(token, ledgerId, rowNumber);
      if (editingTicket && editingTicket.rowNumber === rowNumber) setEditingTicket(null);
      ticketLogStatus.textContent = `Deleted ${ticket.customerName || "ticket"} from the log.`;
      await refreshTicketLog(); // row numbers shift after a delete, so reload fresh
    } catch (err) {
      deleteBtn.disabled = false;
      ticketLogStatus.textContent = `Could not delete: ${err.message}`;
    }
  }
}

/* ---------------------------------- studio ----------------------------------- */
const studioClientNameInput = el("studioClientName");
const studioGarmentDescriptionInput = el("studioGarmentDescription");
const studioArrivalDateInput = el("studioArrivalDate");
const studioSalespersonInput = el("studioSalesperson");
const studioSaveBtn = el("studioSaveBtn");
const studioSaveStatus = el("studioSaveStatus");

const studioSearch = el("studioSearch");
const studioClearFiltersBtn = el("studioClearFiltersBtn");
const studioRefreshBtn = el("studioRefreshBtn");
const studioLogStatus = el("studioLogStatus");
const studioLogBody = el("studioLogBody");
const studioStats = el("studioStats");

const studioStatusFilterEls = {
  wrap: el("studioStatusFilterWrap"), btn: el("studioStatusFilterBtn"), panel: el("studioStatusFilterPanel"),
  options: el("studioStatusFilterOptions"), allBtn: el("studioStatusFilterAll"), noneBtn: el("studioStatusFilterNone"),
};
const studioSalespersonFilterEls = {
  wrap: el("studioSalespersonFilterWrap"), btn: el("studioSalespersonFilterBtn"), panel: el("studioSalespersonFilterPanel"),
  options: el("studioSalespersonFilterOptions"), allBtn: el("studioSalespersonFilterAll"), noneBtn: el("studioSalespersonFilterNone"),
};
let studioCache = [];
const studioStatusFilter = createMultiSelectFilter(studioStatusFilterEls, STUDIO_STATUSES, "Status", () => renderStudioLog());
const studioSalespersonFilter = createMultiSelectFilter(studioSalespersonFilterEls, SALESPEOPLE, "Salesperson", () => renderStudioLog());

function clearStudioForm() {
  studioClientNameInput.value = "";
  studioGarmentDescriptionInput.value = "";
  studioArrivalDateInput.value = "";
  studioSalespersonInput.value = "";
}

studioSaveBtn.addEventListener("click", async () => {
  const clientName = studioClientNameInput.value.trim();
  const garmentDescription = studioGarmentDescriptionInput.value.trim();
  if (!clientName || !garmentDescription) {
    alert("Please fill in at least Client Name and Garment Description.");
    return;
  }

  studioSaveBtn.disabled = true;
  studioSaveStatus.textContent = "Saving…";
  try {
    const token = await auth.getValidToken();
    const ledgerId = await getOrCreateLedger(token);
    await getOrCreateStudioTab(token, ledgerId);
    await appendStudioEntry(token, ledgerId, {
      id: crypto.randomUUID ? crypto.randomUUID() : `${Date.now()}-${Math.random().toString(36).slice(2)}`,
      createdAt: new Date().toLocaleString(),
      clientName,
      garmentDescription,
      arrivalDate: studioArrivalDateInput.value ? new Date(`${studioArrivalDateInput.value}T00:00:00`).toLocaleDateString() : "",
      salesperson: studioSalespersonInput.value,
      status: STUDIO_STATUSES[0],
    });
    clearStudioForm();
    studioSaveStatus.textContent = "Added to studio.";
    refreshStudioLog();
  } catch (err) {
    studioSaveStatus.textContent = `Could not save: ${err.message}`;
    alert(`Add to Studio failed: ${err.message}`);
  } finally {
    studioSaveBtn.disabled = false;
  }
});

function renderStudioLog() {
  const search = studioSearch.value.trim().toLowerCase();

  const filtered = studioCache.filter((entry) => {
    if (search && !entry.clientName.toLowerCase().includes(search) && !(entry.salesperson || "").toLowerCase().includes(search)) return false;
    if (!studioStatusFilter.matches(entry.status)) return false;
    if (!studioSalespersonFilter.matches(entry.salesperson)) return false;
    return true;
  });

  studioLogStatus.textContent =
    filtered.length === studioCache.length
      ? `${studioCache.length} item${studioCache.length === 1 ? "" : "s"} in studio.`
      : `Showing ${filtered.length} item${filtered.length === 1 ? "" : "s"} out of ${studioCache.length} logged.`;

  if (!filtered.length) {
    studioLogBody.innerHTML = `<tr><td colspan="7" class="log-status">No studio items match yet.</td></tr>`;
    return;
  }

  studioLogBody.innerHTML = filtered
    .slice()
    .reverse()
    .map((entry) => {
      const statusOptions = STUDIO_STATUSES.map((status) => `<option value="${status}" ${status === entry.status ? "selected" : ""}>${status}</option>`).join("");
      const convertedNote = entry.convertedAt ? `<span class="converted-note">Converted ${escapeHtml(entry.convertedAt)}</span>` : "";
      return `
        <tr data-row="${entry.rowNumber}">
          <td data-label="Client"><span class="cell-value">${escapeHtml(entry.clientName)}</span></td>
          <td data-label="Garment"><span class="cell-value">${escapeHtml(entry.garmentDescription)}</span></td>
          <td data-label="Arrival Date"><span class="cell-value">${escapeHtml(entry.arrivalDate || "—")}</span></td>
          <td data-label="Salesperson"><span class="cell-value">${escapeHtml(entry.salesperson || "—")}</span></td>
          <td data-label="Status"><span class="cell-value"><select class="status-select studio-status-select" data-row="${entry.rowNumber}" data-status="${escapeHtml(entry.status)}">${statusOptions}</select></span></td>
          <td data-label="Status Date" class="status-date-cell"><span class="cell-value">${escapeHtml(shortTime(entry.statusDate) || "—")}</span></td>
          <td data-label="Actions">
            <span class="cell-value ticket-actions">
              <button type="button" class="icon-btn studio-edit-btn" data-row="${entry.rowNumber}" title="Edit" aria-label="Edit">${ICONS.edit}</button>
              <button type="button" class="icon-btn convert-btn" data-row="${entry.rowNumber}" title="Convert to Alteration Ticket" aria-label="Convert to Alteration Ticket" ${entry.convertedAt ? "disabled" : ""}>${ICONS.convert}</button>
              <button type="button" class="icon-btn icon-btn-danger studio-delete-btn" data-row="${entry.rowNumber}" title="Delete" aria-label="Delete">${ICONS.delete}</button>
              ${convertedNote}
            </span>
          </td>
        </tr>`;
    })
    .join("");
}

async function refreshStudioLog() {
  if (!auth.hasValidSession()) {
    studioLogStatus.textContent = "Sign in to load the studio log.";
    return;
  }
  studioLogStatus.textContent = "Loading…";
  try {
    const token = await auth.getValidToken();
    const ledgerId = await getOrCreateLedger(token);
    await getOrCreateStudioTab(token, ledgerId);
    studioCache = await listStudioEntries(token, ledgerId);
    const inStudioCount = studioCache.filter((e) => e.status !== "Completed").length;
    studioStats.innerHTML = `<strong>${studioCache.length}</strong> total · <span class="stat-amber">${inStudioCount} active</span>`;
    renderStudioLog();
  } catch (err) {
    studioLogStatus.textContent = `Could not load studio log: ${err.message}`;
  }
}

studioRefreshBtn.addEventListener("click", refreshStudioLog);
studioSearch.addEventListener("input", renderStudioLog);
studioClearFiltersBtn.addEventListener("click", () => {
  studioSearch.value = "";
  studioStatusFilter.reset();
  studioSalespersonFilter.reset();
  renderStudioLog();
});

studioLogBody.addEventListener("change", async (event) => {
  const select = event.target.closest(".studio-status-select");
  if (!select) return;
  const rowNumber = Number(select.dataset.row);
  const entry = studioCache.find((item) => item.rowNumber === rowNumber);
  if (!entry) return;
  const previousStatus = entry.status;
  entry.status = select.value;
  select.dataset.status = select.value;
  try {
    const token = await auth.getValidToken();
    const ledgerId = await getOrCreateLedger(token);
    const now = await updateStudioStatus(token, ledgerId, rowNumber, select.value);
    entry.statusDate = now;
    const dateCell = select.closest("tr")?.querySelector(".status-date-cell .cell-value");
    if (dateCell) dateCell.textContent = now;
  } catch (err) {
    entry.status = previousStatus;
    select.value = previousStatus;
    select.dataset.status = previousStatus;
    studioLogStatus.textContent = `Could not update status: ${err.message}`;
  }
});

/* ---------------------------- studio edit modal -------------------------------- */
let studioEditRowNumber = null;

// Arrival Date is stored as a locale display string (e.g. "8/16/2026"), not
// ISO — convert it to the yyyy-mm-dd shape a date input needs.
function localeDateToInputValue(localeDateStr) {
  if (!localeDateStr) return "";
  const parsed = new Date(localeDateStr);
  if (Number.isNaN(parsed.getTime())) return "";
  const yyyy = parsed.getFullYear();
  const mm = String(parsed.getMonth() + 1).padStart(2, "0");
  const dd = String(parsed.getDate()).padStart(2, "0");
  return `${yyyy}-${mm}-${dd}`;
}

function openStudioEditModal(entry) {
  studioEditRowNumber = entry.rowNumber;
  studioEditClientName.value = entry.clientName || "";
  studioEditGarmentDescription.value = entry.garmentDescription || "";
  studioEditArrivalDate.value = localeDateToInputValue(entry.arrivalDate);
  studioEditSalesperson.value = entry.salesperson || "";
  studioEditModal.hidden = false;
  studioEditClientName.focus();
}

function closeStudioEditModal() {
  studioEditModal.hidden = true;
  studioEditRowNumber = null;
}

studioEditCancelBtn.addEventListener("click", closeStudioEditModal);

studioEditSaveBtn.addEventListener("click", async () => {
  if (studioEditRowNumber === null) return;
  const rowNumber = studioEditRowNumber;
  const entry = studioCache.find((item) => item.rowNumber === rowNumber);
  if (!entry) { closeStudioEditModal(); return; }

  const clientName = studioEditClientName.value.trim();
  const garmentDescription = studioEditGarmentDescription.value.trim();
  if (!clientName || !garmentDescription) {
    alert("Please fill in at least Client Name and Garment Description.");
    return;
  }

  const updated = {
    clientName,
    garmentDescription,
    arrivalDate: studioEditArrivalDate.value ? new Date(`${studioEditArrivalDate.value}T00:00:00`).toLocaleDateString() : "",
    salesperson: studioEditSalesperson.value,
  };

  studioEditSaveBtn.disabled = true;
  studioEditSaveBtn.textContent = "Saving…";
  try {
    const token = await auth.getValidToken();
    const ledgerId = await getOrCreateLedger(token);
    const now = await updateStudioEntry(token, ledgerId, rowNumber, updated);
    Object.assign(entry, updated, { statusDate: now });
    studioLogStatus.textContent = `Updated ${clientName}.`;
    closeStudioEditModal();
    renderStudioLog();
  } catch (err) {
    studioLogStatus.textContent = `Could not save changes: ${err.message}`;
  } finally {
    studioEditSaveBtn.disabled = false;
    studioEditSaveBtn.textContent = "Save Changes";
  }
});

studioLogBody.addEventListener("click", async (event) => {
  const editBtn = event.target.closest(".studio-edit-btn");
  if (editBtn) {
    const rowNumber = Number(editBtn.dataset.row);
    const entry = studioCache.find((item) => item.rowNumber === rowNumber);
    if (!entry) return;
    openStudioEditModal(entry);
    return;
  }

  const convertBtn = event.target.closest(".convert-btn");
  if (convertBtn) {
    const rowNumber = Number(convertBtn.dataset.row);
    const entry = studioCache.find((item) => item.rowNumber === rowNumber);
    if (!entry) return;

    clearAllFields();
    convertingStudioRowNumber = rowNumber; // marked converted only once this ticket is actually saved
    customerNameInput.value = entry.clientName;
    if (entry.salesperson) salespersonInput.value = entry.salesperson;
    renderOutput();
    saveToStorage();
    setView("newTicket");
    saveStatus.textContent = `Started from studio item for ${entry.clientName}. Fill in Tailor, Due Date, and garments, then Save Ticket — this studio item is marked converted once you save.`;
    return;
  }

  const deleteBtn = event.target.closest(".studio-delete-btn");
  if (deleteBtn) {
    const rowNumber = Number(deleteBtn.dataset.row);
    const entry = studioCache.find((item) => item.rowNumber === rowNumber);
    if (!entry) return;
    const confirmed = window.confirm(`Remove ${entry.clientName || "this item"} from the studio log? This can't be undone.`);
    if (!confirmed) return;

    deleteBtn.disabled = true;
    try {
      const token = await auth.getValidToken();
      const ledgerId = await getOrCreateLedger(token);
      await deleteStudioEntry(token, ledgerId, rowNumber);
      studioLogStatus.textContent = `Removed ${entry.clientName || "item"} from the studio log.`;
      await refreshStudioLog();
    } catch (err) {
      deleteBtn.disabled = false;
      studioLogStatus.textContent = `Could not delete: ${err.message}`;
    }
  }
});
// Finds the sheet row for the ticket being edited right now. Row numbers move when anyone
// deletes a row, so never trust a number remembered from earlier.
async function resolveEditingRow(token, ledgerId) {
  if (!editingTicket.id && !editingTicket.driveFileId) return; // very old row: keep the remembered row number
  const list = await listTickets(token, ledgerId);
  const match = list.find((t) => (editingTicket.id && t.id === editingTicket.id) || (editingTicket.driveFileId && t.driveFileId === editingTicket.driveFileId));
  if (!match) throw new Error("This ticket is no longer in the log, so it can't be updated. Use New Ticket to start a fresh one.");
  editingTicket.rowNumber = match.rowNumber;
}

let saveInFlight = false;
// Saves (or updates) the ticket. Resolves true when it is saved, and the form has been
// reset to a blank new ticket; false when it was not saved (missing fields, canceled, error).
async function performSave() {
  if (saveInFlight) return false; // ignore double-clicks while a save is running
  saveInFlight = true;
  driveSaveBtn.disabled = true;
  try {
    const missing = validateBeforePrint();
    if (missing.length) {
      alert(`Please complete these required fields before saving:\n- ${missing.join("\n- ")}`);
      revealFirstIncompleteGarment();
      return false;
    }

    saveStatus.textContent = "Preparing…";
    renderOutput();
    const ticketData = buildTicketData();
    const formState = buildState();

    const safeName = formatFileBaseName(ticketData.customerName).slice(0, 40);
    const datePart = new Date(ticketData.createdAt).toISOString().slice(0, 10);
    const filename = `JM_ALT_${safeName}_${datePart}_${formatFileTime(new Date(ticketData.createdAt))}.docx`;

    const token = await auth.getValidToken();
    const docxBlob = await buildDocxBlob(ticketData);
    const mimeType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

    let ledgerId = null;
    let savedLabelNumber = "";
    if (editingTicket) {
      ledgerId = await getOrCreateLedger(token);
      await resolveEditingRow(token, ledgerId);
    }

    if (editingTicket && editingTicket.driveFileId) {
      // Overwrite the same file and the same log row — no folder picker needed.
      saveStatus.textContent = "Updating file in Drive…";
      const updated = await updateFileInDrive(token, editingTicket.driveFileId, { filename, blob: docxBlob, mimeType });

      saveStatus.textContent = "Updating ticket log…";
      await updateTicketRecord(token, ledgerId, editingTicket.rowNumber, {
        customerName: ticketData.customerName,
        tailor: ticketData.tailor,
        salesperson: ticketData.salesperson,
        dueDate: ticketData.dueDate,
        rush: ticketData.rush,
        balance: ticketData.balanceDisplay,
        docxFilename: filename,
        driveLink: updated.webViewLink || editingTicket.driveLink || `https://drive.google.com/file/d/${editingTicket.driveFileId}/view`,
        formState,
        driveFileId: editingTicket.driveFileId,
      });

      const updatedName = ticketData.customerName;
      clearAllFields();
      showToast(`Updated ticket for ${updatedName}`);
      return true;
    }

    // Either a brand-new ticket, or a reopened ticket that predates file
    // tracking (no driveFileId) — ask where to save, then either append a
    // new row or, if we know the row, upgrade it in place.
    saveStatus.textContent = "Choose a Google Drive folder…";
    const selectedFolder = await chooseDriveFolder(token, driveFolderDom);
    if (!selectedFolder) {
      saveStatus.textContent = "Google save canceled";
      return false;
    }

    saveStatus.textContent = "Uploading to Drive…";
    const uploaded = await uploadFileToDrive(token, { filename, blob: docxBlob, mimeType, folderId: selectedFolder.id });
    const driveLink = uploaded.webViewLink || `https://drive.google.com/file/d/${uploaded.id}/view`;

    saveStatus.textContent = "Logging ticket…";
    ledgerId = ledgerId || await getOrCreateLedger(token);

    if (editingTicket) {
      // Known row, but no prior file reference — upgrade the existing row
      // rather than creating a duplicate.
      await updateTicketRecord(token, ledgerId, editingTicket.rowNumber, {
        customerName: ticketData.customerName,
        tailor: ticketData.tailor,
        salesperson: ticketData.salesperson,
        dueDate: ticketData.dueDate,
        rush: ticketData.rush,
        balance: ticketData.balanceDisplay,
        docxFilename: filename,
        driveLink,
        formState,
        driveFileId: uploaded.id,
      });
      setEditingTicket({ ...editingTicket, driveFileId: uploaded.id });
    } else {
      const ticketNumber = await getNextTicketNumber(token, ledgerId);
      savedLabelNumber = ticketNumber || "";
      const created = await appendTicketRow(token, ledgerId, {
        id: crypto.randomUUID ? crypto.randomUUID() : `${Date.now()}-${Math.random().toString(36).slice(2)}`,
        createdAt: ticketData.createdDisplay,
        customerName: ticketData.customerName,
        tailor: ticketData.tailor,
        salesperson: ticketData.salesperson,
        dueDate: ticketData.dueDate,
        rush: ticketData.rush,
        balance: ticketData.balanceDisplay,
        status: DEFAULT_NEW_STATUS,
        statusHistory: [{ status: DEFAULT_NEW_STATUS, at: ticketData.createdDisplay }],
        docxFilename: filename,
        driveLink,
        formState,
        driveFileId: uploaded.id,
        ticketNumber,
      });
      if (created.rowNumber) {
        setEditingTicket({ id: null, rowNumber: created.rowNumber, driveFileId: uploaded.id, customerName: ticketData.customerName });
      }

      if (convertingStudioRowNumber !== null) {
        const studioRowToMark = convertingStudioRowNumber;
        convertingStudioRowNumber = null;
        try {
          await markStudioConverted(token, ledgerId, studioRowToMark);
        } catch (err) {
          saveStatus.textContent += ` (Saved, but couldn't mark the studio item converted: ${err.message})`;
        }
      }
    }

    const savedName = ticketData.customerName;
    clearAllFields();
    showToast(`Ticket${savedLabelNumber ? ` #${savedLabelNumber}` : ""} saved for ${savedName}`);
    return true;
  } catch (err) {
    saveStatus.textContent = `Drive error: ${err.message}`;
    alert(`Save failed: ${err.message}`);
    return false;
  } finally {
    saveInFlight = false;
    driveSaveBtn.disabled = false;
  }
}

driveSaveBtn.addEventListener("click", async () => {
  if (await performSave()) setView("ticketLog");
});


/* ---------------------------------- wiring ----------------------------------- */
function addGarmentItem(garmentType) {
  // Minimize whatever tile you were just working on, regardless of whether
  // it has anything in it yet, so the newly added tile is the one clear
  // focal point.
  // New pieces always go at the end; use the arrows on an open tile to move them.
  const insertAt = garmentItems.length;
  garmentItems.forEach((it) => collapsedItemIds.add(String(it._uid)));

  const item = createEmptyItem(garmentType);
  garmentItems.splice(insertAt, 0, item);
  renderGarmentItems();
  onInputChange();
  const firstField = document.getElementById(`sizeDescription-${item._uid}`);
  if (firstField) {
    firstField.scrollIntoView({ behavior: "smooth", block: "center" });
    firstField.focus();
  }
}

addJacketBtn.addEventListener("click", () => addGarmentItem("jacket"));
addTrouserBtn.addEventListener("click", () => addGarmentItem("trouser"));
addShirtBtn.addEventListener("click", () => addGarmentItem("shirt"));

garmentItemsEl.addEventListener("input", handleDynamicInput);
garmentItemsEl.addEventListener("change", handleDynamicInput);
garmentItemsEl.addEventListener("click", handleDynamicClick);

tailorInput.addEventListener("change", () => { onInputChange(); });

[customerNameInput, tailorInput, salespersonInput, ticketNotesInput, ...document.querySelectorAll('input[name="balanceDue"]')]
  .forEach((elm) => elm.addEventListener("input", onInputChange));

// Balance radios: clicking the one that's already selected clears it, so
// Balance can be left empty. The browser changes the selection on click, so
// we note what was selected just before the press (mouse, touch or Space).
{
  const balanceGroup = document.querySelector('input[name="balanceDue"]').closest(".inline-choices");
  let balanceBeforePress = null;
  const notePress = () => { balanceBeforePress = document.querySelector('input[name="balanceDue"]:checked'); };
  balanceGroup.addEventListener("pointerdown", notePress, true);
  balanceGroup.addEventListener("keydown", (event) => { if (event.key === " ") notePress(); }, true);
  balanceGroup.addEventListener("click", (event) => {
    const radio = event.target.closest('input[name="balanceDue"]');
    if (!radio) return;
    if (balanceBeforePress === radio) {
      radio.checked = false;
      onInputChange();
    }
    balanceBeforePress = null;
  });
}

if (!dueDateHiddenInput) dueDateInput.addEventListener("input", onInputChange);

function isIOSDevice() {
  const ua = navigator.userAgent || "";
  const isIOS = /iPad|iPhone|iPod/.test(ua);
  const isIpadOS = /Macintosh/.test(ua) && navigator.maxTouchPoints > 1;
  return isIOS || isIpadOS;
}

function setupIOSDateFallback() {
  if (!isIOSDevice()) return;
  const original = dueDateInput;
  const wrapper = document.createElement("div");
  wrapper.className = "ios-date-wrapper";
  const display = document.createElement("input");
  display.type = "text";
  display.id = "dueDateDisplay";
  display.placeholder = "MM/DD/YYYY";
  display.readOnly = true;
  display.inputMode = "none";
  display.autocomplete = "off";
  display.setAttribute("aria-label", "Due Date");
  original.id = "dueDateHidden";
  original.name = "dueDateHidden";
  Object.assign(original.style, { position: "absolute", opacity: "0", pointerEvents: "none", height: "0", width: "0", border: "0", padding: "0", margin: "0" });
  original.setAttribute("aria-hidden", "true");
  original.parentNode.insertBefore(wrapper, original);
  wrapper.appendChild(display);
  wrapper.appendChild(original);
  dueDateHiddenInput = original;
  dueDateDisplayInput = display;
  const openPicker = () => { dueDateHiddenInput.focus(); dueDateHiddenInput.click(); };
  display.addEventListener("click", openPicker);
  display.addEventListener("focus", openPicker);
  dueDateHiddenInput.addEventListener("change", () => { updateDueDateDisplay(); onInputChange(); });
  updateDueDateDisplay();
}

setupIOSDateFallback();
blankSig = stateSig();
savedSig = blankSig;
loadFromStorage();
updateAuthGate();
populateSizeDatalists();
