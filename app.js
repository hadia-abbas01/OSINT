"use strict";

const modes = {
  phone: {
    title: "Phone", label: "Phone number", inputMode: "tel", maxLength: 32,
    placeholder: "e.g. +92 3XX XXXXXXX",
    hint: "Use a Pakistani local number or include the international country code. Results describe number metadata."
  },
  people: {
    title: "People", label: "Public name or username", inputMode: "text", maxLength: 100,
    placeholder: "Enter a public name or username",
    hint: "Search public profiles and published information. A matching name or handle is a lead."
  },
  email: {
    title: "Email", label: "Email address", inputMode: "email", maxLength: 254,
    placeholder: "name@example.com",
    hint: "Enter a supplied email address to check format and deliverability signals."
  }
};
const statusNames = {
  ok: "Result", no_data: "No match", not_configured: "Key required",
  rate_limited: "Rate limited", error: "Error", pending: "Waiting", cancelled: "Stopped"
};
const historyKey = "hadia-abbas.people-phone.reports.v1";
const historyLimit = 25;

const $ = (id) => document.getElementById(id);
const modeButtons = [...document.querySelectorAll(".mode-button")];
const navButtons = [...document.querySelectorAll(".nav-button")];
const queryValue = $("query-value");
const queryContext = $("query-context");
const runButton = $("run-button");
const cancelButton = $("cancel-button");
const exportButton = $("export-button");
const resultList = $("result-list");
const cards = new Map();
const drafts = new Map();
let kind = "phone";
let connection = "pending";
let checks = [];
let controller = null;
let completeReport = null;
let renderedKind = null;
let reportHistory = readHistory();

function make(tag, className, value) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (value !== undefined) node.textContent = value;
  return node;
}

function setMessage(id, message = "") {
  const element = $(id);
  element.textContent = message;
  element.hidden = !message;
}

function validReport(report) {
  return report && typeof report.id === "string" && Object.hasOwn(modes, report.kind)
    && typeof report.value === "string" && Array.isArray(report.results)
    && report.results.every((result) => result && typeof result.id === "string");
}

function readHistory() {
  try {
    const items = JSON.parse(localStorage.getItem(historyKey) || "[]");
    return Array.isArray(items) ? items.filter(validReport).slice(0, historyLimit) : [];
  } catch {
    return [];
  }
}

function writeHistory(next) {
  try {
    localStorage.setItem(historyKey, JSON.stringify(next));
    reportHistory = next;
    setMessage("archive-error");
    renderReports();
  } catch {
    setMessage("archive-error", "This browser could not update saved reports.");
  }
}

function saveReport(report) {
  if (!validReport(report) || !report.results.some((result) => result.status === "ok")) return;
  const next = [report, ...reportHistory.filter((item) => item.id !== report.id)].slice(0, historyLimit);
  writeHistory(next);
}

function setView(next, focus = false) {
  $("investigate-view").hidden = next !== "investigate";
  $("reports-view").hidden = next !== "reports";
  for (const button of navButtons) button.setAttribute("aria-pressed", String(button.dataset.view === next));
  if (focus) $("results-heading").focus({ preventScroll: true });
}

function availableChecks() {
  return checks.filter((check) => check.configured && check.kinds.includes(kind));
}

function updateControls() {
  const busy = Boolean(controller);
  runButton.disabled = busy || connection !== "ready" || availableChecks().length === 0;
  runButton.textContent = busy ? "Investigation running" : "Run investigation";
  cancelButton.hidden = !busy;
  queryValue.disabled = busy;
  queryContext.disabled = busy || kind !== "people";
  for (const button of modeButtons) button.disabled = busy;
}

async function checkConnection() {
  if (controller) return;
  connection = "pending";
  $("connection").dataset.state = connection;
  $("connection-text").textContent = "Checking server";
  updateControls();
  try {
    const response = await fetch("/api/health", { cache: "no-store" });
    if (!response.ok) throw new Error("Server unavailable");
    const health = await response.json();
    if (health.status !== "ok" || !Array.isArray(health.checks)) throw new Error("Unexpected health response");
    checks = health.checks.filter((check) => check && /^check-\d{2}$/.test(check.id) && Array.isArray(check.kinds));
    connection = "ready";
    $("connection-text").textContent = "Server connected";
  } catch {
    checks = [];
    connection = "error";
    $("connection-text").textContent = "Server unavailable";
  } finally {
    $("connection").dataset.state = connection;
    updateControls();
  }
}

function resetResult() {
  completeReport = null;
  renderedKind = null;
  cards.clear();
  resultList.replaceChildren();
  $("result-empty").hidden = false;
  $("result-body").hidden = true;
  $("result-caption").textContent = "Completed checks appear here.";
  exportButton.hidden = true;
  setMessage("export-error");
}

function selectKind(next) {
  if (!Object.hasOwn(modes, next) || controller) return;
  if (next !== kind) {
    drafts.set(kind, queryValue.value);
    kind = next;
    queryValue.value = drafts.get(kind) || "";
    if (renderedKind && renderedKind !== kind) resetResult();
  }
  const mode = modes[kind];
  for (const button of modeButtons) button.setAttribute("aria-pressed", String(button.dataset.kind === kind));
  $("query-heading").textContent = mode.title + " investigation";
  $("query-label").textContent = mode.label;
  queryValue.inputMode = mode.inputMode;
  queryValue.maxLength = mode.maxLength;
  queryValue.placeholder = mode.placeholder;
  $("query-hint").textContent = mode.hint;
  $("context-field").hidden = kind !== "people";
  setMessage("query-error");
  updateControls();
}

function safeLink(value) {
  try {
    const url = new URL(value);
    if ((url.protocol === "https:" || url.protocol === "http:") && !url.username && !url.password) return url;
  } catch {
    return null;
  }
  return null;
}

function formatField(name) {
  const formatted = name.replace(/_/g, " ").replace(/([A-Z])/g, " $1").trim();
  return formatted.charAt(0).toUpperCase() + formatted.slice(1);
}

function resultDetails(data) {
  const details = make("div", "result-details");
  const fields = Object.entries(data).flatMap(([name, value]) => {
    if (["string", "number", "boolean"].includes(typeof value) && !safeLink(value)) return [[name, value]];
    if (Array.isArray(value) && value.length && value.every((item) => typeof item === "string")) {
      return [[name, value.join(" · ")]];
    }
    return [];
  }).slice(0, 14);
  if (fields.length) {
    const list = make("dl", "result-fields");
    for (const [name, value] of fields) {
      list.append(
        make("dt", "", formatField(name)),
        make("dd", "", typeof value === "boolean" ? (value ? "Yes" : "No") : String(value))
      );
    }
    details.append(list);
  }
  const records = Array.isArray(data.matches) ? data.matches.slice(0, 6) : [];
  if (records.length) {
    const list = make("ul", "evidence-links");
    for (const record of records) {
      const url = safeLink(record?.url);
      if (!url) continue;
      const item = make("li");
      const link = make("a", "", record.title || "View public record");
      link.href = url.href;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      item.append(link);
      if (record.snippet) item.append(make("p", "field-hint", record.snippet));
      list.append(item);
    }
    details.append(list);
  }
  return details;
}

function renderCard(result, fallbackNumber = cards.size + 1) {
  const data = result.data;
  const hasDetails = data && typeof data === "object" && Object.keys(data).length > 0;
  const old = cards.get(result.id);
  const card = make(hasDetails ? "details" : "article", "result-card");
  const title = make(hasDetails ? "summary" : "div", "result-title");
  const copy = make("div", "result-card-copy");
  const alias = /^check-(\d{2})$/.exec(result.id);
  copy.append(make("strong", "", "Check " + (alias?.[1] || String(fallbackNumber).padStart(2, "0"))));
  if (result.summary) {
    const summary = !alias && result.name ? result.summary.replaceAll(result.name, "This check") : result.summary;
    copy.append(make("span", "", summary));
  }
  const status = Object.hasOwn(statusNames, result.status) ? result.status : "error";
  const badge = make("span", "result-status", statusNames[status]);
  badge.dataset.status = status;
  title.append(copy, badge);
  card.append(title);
  if (hasDetails) {
    card.open = Boolean(old?.open);
    card.append(resultDetails(data));
  }
  if (old) old.replaceWith(card);
  else resultList.append(card);
  cards.set(result.id, card);
}

function showProgress(queryKind, value, selected) {
  resetResult();
  renderedKind = queryKind;
  $("result-empty").hidden = true;
  $("result-body").hidden = false;
  $("result-caption").textContent = "Checks appear as they finish.";
  $("result-target").textContent = value;
  $("progress-label").textContent = "Starting investigation";
  const bar = $("result-progress");
  bar.hidden = false;
  bar.max = Math.max(selected.length, 1);
  bar.value = 0;
  for (const check of selected) renderCard({ id: check.id, status: "pending" });
}

function showComplete(report) {
  completeReport = report;
  renderedKind = report.kind;
  $("result-empty").hidden = true;
  $("result-body").hidden = false;
  $("result-caption").textContent = "Open a completed check to view its details.";
  $("result-target").textContent = report.value;
  $("result-progress").hidden = true;
  const successes = report.results.filter((result) => result.status === "ok").length;
  $("progress-label").textContent = report.results.length + " checked · " + successes + " with results";
  report.results.forEach((result, index) => renderCard(result, index + 1));
  exportButton.hidden = false;
}

function showInterrupted(selected, finished, cancelled) {
  $("result-progress").hidden = true;
  $("progress-label").textContent = cancelled ? "Stopped waiting" : "Investigation interrupted";
  $("result-caption").textContent = cancelled
    ? "Results received so far appear below. Requests already sent can still finish and use credits."
    : "Results received before the interruption appear below.";
  for (const check of selected) {
    if (!finished.has(check.id)) renderCard({ id: check.id, status: "cancelled" });
  }
}

async function consumeEvents(response, onEvent) {
  if (!response.body) throw new Error("The server returned no response stream.");
  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let buffer = "";

  function dispatch(block) {
    let event = "message";
    const dataLines = [];
    for (const line of block.split(/\r?\n/)) {
      if (line.startsWith("event:")) event = line.slice(6).trim();
      else if (line.startsWith("data:")) dataLines.push(line.slice(5).trimStart());
    }
    if (dataLines.length) onEvent(event, JSON.parse(dataLines.join("\n")));
  }

  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      let separator = /\r?\n\r?\n/.exec(buffer);
      while (separator) {
        dispatch(buffer.slice(0, separator.index));
        buffer = buffer.slice(separator.index + separator[0].length);
        separator = /\r?\n\r?\n/.exec(buffer);
      }
    }
    buffer += decoder.decode();
    if (buffer.trim()) dispatch(buffer);
  } finally {
    reader.releaseLock();
  }
}

async function responseError(response, fallback) {
  try {
    const payload = await response.json();
    return typeof payload.error === "string" ? payload.error : fallback;
  } catch {
    return fallback;
  }
}

async function investigate(event) {
  event.preventDefault();
  if (controller || connection !== "ready") return;
  const value = queryValue.value.trim();
  let selected = availableChecks();
  if (!value || !selected.length) {
    setMessage("query-error", "Enter an input for a mode with available checks.");
    return;
  }
  setMessage("query-error");
  const payload = { kind, value };
  const context = queryContext.value.trim();
  if (kind === "people" && context) payload.context = context;
  const completedIds = new Set();
  let report = null;
  let accepted = false;
  controller = new AbortController();
  updateControls();
  setView("investigate");
  showProgress(kind, value, selected);

  try {
    const response = await fetch("/api/investigate", {
      method: "POST", signal: controller.signal,
      headers: { "Content-Type": "application/json", Accept: "text/event-stream" },
      body: JSON.stringify(payload)
    });
    if (!response.ok) throw new Error(await responseError(response, "The investigation could not start."));
    accepted = true;
    await consumeEvents(response, (eventName, data) => {
      if (eventName === "start") {
        if (Array.isArray(data.providers)) selected = data.providers.map((id) => ({ id }));
        showProgress(kind, typeof data.value === "string" ? data.value : value, selected);
        $("progress-label").textContent = "Running " + selected.length + (selected.length === 1 ? " check" : " checks");
      } else if (eventName === "provider" && data && typeof data.id === "string") {
        renderCard(data);
        completedIds.add(data.id);
        $("result-progress").value = completedIds.size;
        $("progress-label").textContent = completedIds.size + " of " + selected.length + " checks complete";
      } else if (eventName === "done" && validReport(data)) {
        report = data;
      } else if (eventName === "error") {
        throw new Error(typeof data.error === "string" ? data.error : "The investigation could not finish.");
      }
    });
    if (!report) throw new Error("The investigation stream ended before the final report.");
    showComplete(report);
    saveReport(report);
  } catch (error) {
    const cancelled = error.name === "AbortError";
    if (accepted || cancelled) showInterrupted(selected, completedIds, cancelled);
    else resetResult();
    if (!cancelled) setMessage("query-error", error.message === "Failed to fetch"
      ? "The server could not be reached. Check the connection and try again." : error.message);
  } finally {
    controller = null;
    updateControls();
  }
}

function formatDate(value) {
  const date = new Date(value);
  return Number.isNaN(date.valueOf()) ? "Time unavailable" : date.toLocaleString();
}

function openReport(report) {
  if (controller) {
    setMessage("archive-error", "Wait for the active investigation to finish before opening a report.");
    return;
  }
  setView("investigate", true);
  selectKind(report.kind);
  queryValue.value = report.value;
  queryContext.value = report.context || "";
  resetResult();
  showComplete(report);
  $("results-heading").scrollIntoView({ block: "nearest" });
}

async function exportReport(report, button, errorId) {
  if (!validReport(report)) return;
  button.disabled = true;
  setMessage(errorId);
  try {
    const response = await fetch("/api/export", {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(report)
    });
    if (!response.ok) throw new Error(await responseError(response, "Could not export the report."));
    const file = URL.createObjectURL(await response.blob());
    const download = make("a");
    download.href = file;
    download.download = "Hadia-Abbas-Investigation-" + new Date().toISOString().slice(0, 10) + ".xlsx";
    document.body.append(download);
    download.click();
    download.remove();
    setTimeout(() => URL.revokeObjectURL(file), 1000);
  } catch (error) {
    setMessage(errorId, error.message);
  } finally {
    button.disabled = false;
  }
}

function renderReports() {
  const container = $("reports-list");
  container.replaceChildren();
  $("history-count").textContent = reportHistory.length;
  $("clear-reports").disabled = !reportHistory.length;
  $("reports-caption").textContent = reportHistory.length
    ? reportHistory.length + (reportHistory.length === 1 ? " report saved in this browser" : " reports saved in this browser")
    : "Reports with successful results appear here.";

  $("reports-table").hidden = !reportHistory.length;
  $("reports-empty").hidden = Boolean(reportHistory.length);
  for (const report of reportHistory) {
    const row = make("tr");
    const identity = make("td", "report-name");
    const mode = modes[report.kind].title;
    const saved = formatDate(report.investigated_at);
    identity.append(make("strong", "", report.value), make("small", "report-compact-metadata", mode + " · " + saved));
    const actions = make("div", "report-actions");
    const actionCell = make("td");
    const open = make("button", "secondary-button", "Open");
    open.type = "button";
    open.setAttribute("aria-label", "Open report for " + report.value);
    open.addEventListener("click", () => openReport(report));
    const exportAction = make("button", "secondary-button", "Export");
    exportAction.type = "button";
    exportAction.setAttribute("aria-label", "Export report for " + report.value);
    exportAction.addEventListener("click", () => exportReport(report, exportAction, "archive-error"));
    actions.append(open, exportAction);
    actionCell.append(actions);
    row.append(identity, make("td", "report-metadata", mode), make("td", "report-metadata", saved), actionCell);
    container.append(row);
  }
}

for (const button of navButtons) button.addEventListener("click", () => setView(button.dataset.view));
for (const button of modeButtons) button.addEventListener("click", () => selectKind(button.dataset.kind));
$("query-form").addEventListener("submit", investigate);
cancelButton.addEventListener("click", () => controller?.abort());
exportButton.addEventListener("click", () => exportReport(completeReport, exportButton, "export-error"));
$("clear-reports").addEventListener("click", () => {
  if (reportHistory.length && window.confirm("Clear all investigation reports saved in this browser?")) writeHistory([]);
});
window.addEventListener("storage", (event) => {
  if (event.key === historyKey || event.key === null) {
    reportHistory = readHistory();
    renderReports();
  }
});
renderReports();
checkConnection();
