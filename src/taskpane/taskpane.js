/**
 * taskpane.js — Controller for the Diary Add-in task pane.
 *
 * Responsibilities:
 *   - Wire up Quick Action buttons (New Entry, Refresh Index, Refresh Stats).
 *   - Load and display document statistics on open.
 *   - Render a navigable, interactive entry list (newest first).
 *     Each row has a Navigate (→) button and a Delete (🗑) button.
 *   - Show/hide the over-limit warning card.
 *
 * Diary Word Add-in  |  Office.js  |  WPS-compatible
 */

import {
  addNewEntry,
  refreshIndex,
  getStats,
  navigateToEntry,
  deleteEntry,
} from "../lib/diary-core.js";
import { showStatus } from "../lib/utils.js";

// ─────────────────────────────────────────────
// Office initialisation
// ─────────────────────────────────────────────

Office.initialize = function (reason) {
  console.log("[DiaryTaskPane] Office.initialize:", reason);
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", onDOMReady);
  } else {
    onDOMReady();
  }
};

// ─────────────────────────────────────────────
// DOM-ready setup
// ─────────────────────────────────────────────

function onDOMReady() {
  bindQuickActionButtons();
  bindEntryListEvents();   // delegate clicks on the entry list
  loadAndRenderStats();
}

// ─────────────────────────────────────────────
// Quick-action button wiring
// ─────────────────────────────────────────────

function bindQuickActionButtons() {
  on("btn-new-entry",     handleNewEntry);
  on("btn-refresh-index", handleRefreshIndex);
  on("btn-load-stats",    handleLoadStats);
}

/** Attach a click handler to an element by ID (no-op if element is absent). */
function on(id, handler) {
  const el = document.getElementById(id);
  if (el) el.addEventListener("click", handler);
}

// ─────────────────────────────────────────────
// Quick-action handlers
// ─────────────────────────────────────────────

async function handleNewEntry() {
  setButtonLoading("btn-new-entry", true);
  try {
    await addNewEntry();
    await loadAndRenderStats(); // keep stats in sync
  } catch (err) {
    showStatus(`Failed to add entry: ${err.message}`, "error");
  } finally {
    setButtonLoading("btn-new-entry", false);
  }
}

async function handleRefreshIndex() {
  setButtonLoading("btn-refresh-index", true);
  try {
    await refreshIndex();
    await loadAndRenderStats();
  } catch (err) {
    showStatus(`Failed to refresh index: ${err.message}`, "error");
  } finally {
    setButtonLoading("btn-refresh-index", false);
  }
}

async function handleLoadStats() {
  setButtonLoading("btn-load-stats", true);
  try {
    await loadAndRenderStats();
  } finally {
    setButtonLoading("btn-load-stats", false);
  }
}

// ─────────────────────────────────────────────
// Entry list — event delegation
// ─────────────────────────────────────────────

/**
 * Attaches a single delegated click listener to the entry list.
 *
 * This handles all Navigate and Delete button clicks regardless of when
 * the list was (re)rendered, eliminating the need to re-attach listeners
 * after each stats refresh.
 *
 * The Navigate button stores `data-date` and `data-bm` (bookmark name)
 * so we pass both to navigateToEntry(), enabling the bookmark fast-path.
 *
 * The Delete button stores `data-date` and presents a confirmation dialog
 * before calling deleteEntry().
 */
function bindEntryListEvents() {
  const ul = document.getElementById("entry-list");
  if (!ul) return;

  ul.addEventListener("click", async (e) => {
    // ── Navigate button ───────────────────────────────────────────────
    const navBtn = e.target.closest(".entry-btn--nav");
    if (navBtn && !navBtn.disabled) {
      e.stopPropagation();
      const { date, bm } = navBtn.dataset;

      navBtn.disabled = true;
      navBtn.textContent = "⏳";
      navBtn.setAttribute("aria-label", `Navigating to entry ${date}…`);

      try {
        await navigateToEntry(date, bm);
      } catch (err) {
        showStatus(`Navigation failed: ${err.message}`, "error");
      } finally {
        navBtn.disabled = false;
        navBtn.textContent = "→";
        navBtn.setAttribute("aria-label", `Navigate to entry ${date}`);
      }
      return;
    }

    // ── Delete button ─────────────────────────────────────────────────
    const delBtn = e.target.closest(".entry-btn--del");
    if (delBtn && !delBtn.disabled) {
      e.stopPropagation();
      const { date } = delBtn.dataset;

      const confirmed = window.confirm(
        `Delete the entry for ${date} and all of its content?\n\n` +
        "This action can be undone with Ctrl+Z, but the index will need to be refreshed."
      );
      if (!confirmed) return;

      delBtn.disabled = true;
      delBtn.textContent = "⏳";
      delBtn.setAttribute("aria-label", `Deleting entry ${date}…`);

      try {
        await deleteEntry(date);
        await loadAndRenderStats(); // re-render list without the deleted entry
      } catch (err) {
        showStatus(`Delete failed: ${err.message}`, "error");
        // Re-enable only if list was not re-rendered (i.e., delete failed)
        delBtn.disabled = false;
        delBtn.textContent = "🗑";
        delBtn.setAttribute("aria-label", `Delete entry ${date}`);
      }
    }
  });
}

// ─────────────────────────────────────────────
// Stats loading and rendering
// ─────────────────────────────────────────────

async function loadAndRenderStats() {
  try {
    const stats = await getStats();
    renderStatCards(stats);
    renderEntryList(stats.entries);
    renderOverLimitWarning(stats.overLimit);
  } catch (err) {
    console.error("[DiaryTaskPane] loadAndRenderStats error:", err);
    showStatus("Could not load stats — is a document open?", "warn");
  }
}

/**
 * Updates the two stat cards (entry count, word count).
 * @param {{ entryCount: number, wordCount: number }} stats
 */
function renderStatCards({ entryCount, wordCount }) {
  setText("stat-entry-count", String(entryCount));
  setText("stat-word-count",  wordCount > 0 ? String(wordCount) : "—");
}

/**
 * Renders the interactive entry list (newest-first).
 *
 * Each row contains:
 *   📅  YYYY/MM/DD  [→]  [🗑]
 *
 * Buttons use `data-date` and `data-bm` attributes; clicks are handled by
 * the delegated listener attached in bindEntryListEvents().
 *
 * @param {{ text: string, bookmarkName: string }[]} entries  newest-first
 */
function renderEntryList(entries) {
  const ul = document.getElementById("entry-list");
  if (!ul) return;

  // Preserve scroll position so the list doesn't jump to the top on refresh.
  const prevScrollTop = ul.scrollTop;
  ul.innerHTML = "";

  if (entries.length === 0) {
    const li       = document.createElement("li");
    li.className   = "diary-entry-list__empty";
    li.textContent = "No diary entries found.";
    ul.appendChild(li);
    return;
  }

  const limit = Math.min(entries.length, 100);

  for (let i = 0; i < limit; i++) {
    const { text, bookmarkName } = entries[i];
    ul.appendChild(buildEntryRow(text, bookmarkName));
  }

  if (entries.length > limit) {
    const li       = document.createElement("li");
    li.className   = "diary-entry-list__empty";
    li.textContent = `… and ${entries.length - limit} more`;
    ul.appendChild(li);
  }

  // Restore scroll — clamp to new max in case the list shrank.
  ul.scrollTop = Math.min(prevScrollTop, ul.scrollHeight);
}

/**
 * Builds a single `<li>` row for the entry list.
 *
 * @param {string} date          "YYYY/MM/DD"
 * @param {string} bookmarkName  e.g. "diary_entry_20240105"
 * @returns {HTMLLIElement}
 */
function buildEntryRow(date, bookmarkName) {
  const li = document.createElement("li");
  li.className = "diary-entry-list__item";

  // Date label
  const label       = document.createElement("span");
  label.className   = "entry-date";
  label.textContent = date;
  label.title       = `Bookmark: ${bookmarkName}`;

  // Navigate button (→)
  const navBtn               = document.createElement("button");
  navBtn.className           = "entry-btn entry-btn--nav";
  navBtn.dataset.date        = date;
  navBtn.dataset.bm          = bookmarkName;
  navBtn.textContent         = "→";
  navBtn.title               = `Jump to entry ${date}`;
  navBtn.setAttribute("aria-label", `Navigate to entry ${date}`);

  // Delete button (🗑)
  const delBtn               = document.createElement("button");
  delBtn.className           = "entry-btn entry-btn--del";
  delBtn.dataset.date        = date;
  delBtn.textContent         = "🗑";
  delBtn.title               = `Delete entry ${date}`;
  delBtn.setAttribute("aria-label", `Delete entry ${date}`);

  li.appendChild(label);
  li.appendChild(navBtn);
  li.appendChild(delBtn);
  return li;
}

/**
 * Shows/hides the over-limit warning and highlights the entry count card.
 * @param {boolean} overLimit
 */
function renderOverLimitWarning(overLimit) {
  const warn = document.getElementById("warn-overlimit");
  const card = document.getElementById("card-entries");
  if (warn) warn.hidden = !overLimit;
  if (card) card.classList.toggle("over-limit", overLimit);
}

// ─────────────────────────────────────────────
// UI helpers
// ─────────────────────────────────────────────

function setText(id, value) {
  const el = document.getElementById(id);
  if (el) el.textContent = value;
}

/**
 * Shows a loading spinner on a button while an async operation runs.
 * Restores the original label when loading is false.
 *
 * @param {string}  id
 * @param {boolean} loading
 */
function setButtonLoading(id, loading) {
  const btn = document.getElementById(id);
  if (!btn) return;

  btn.disabled = loading;

  if (loading) {
    btn.dataset.originalText = btn.textContent;
    btn.textContent          = "⏳ Working…";
  } else if (btn.dataset.originalText) {
    btn.textContent = btn.dataset.originalText;
    delete btn.dataset.originalText;
  }
}
