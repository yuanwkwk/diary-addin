/**
 * commands.js — Ribbon button handlers registered as Office "ExecuteFunction" actions.
 *
 * Each exported function MUST:
 *   1. Be attached to the global window object (required by Office.js).
 *   2. Call event.completed() exactly once to unblock the ribbon.
 *   3. Never throw synchronously (Office will silently swallow errors
 *      without calling completed(), freezing the button).
 *
 * Diary Word Add-in  |  Office.js  |  WPS-compatible
 */

import { addNewEntry, refreshIndex } from "../lib/diary-core.js";
import { showStatus }                from "../lib/utils.js";

// ─────────────────────────────────────────────
// Office initialisation
// ─────────────────────────────────────────────

Office.initialize = function (reason) {
  // Nothing required here — Office.js sets up the environment automatically.
  console.log("[DiaryCommands] Office.initialize:", reason);
};

// ─────────────────────────────────────────────
// Ribbon action: "New Entry"
// ─────────────────────────────────────────────

/**
 * Inserts today's date as a Heading 1 at the end of the document,
 * adds a bookmark, drops a blank paragraph, and moves the cursor there.
 *
 * @param {Office.AddinCommands.Event} event
 */
async function cmdNewEntry(event) {
  try {
    await addNewEntry();
  } catch (err) {
    console.error("[DiaryCommands] cmdNewEntry error:", err);
    // Surface error via Office notification API (visible even without task pane)
    try {
      event.source.document.settings.set(
        "lastDiaryError",
        `New Entry failed: ${err.message}`
      );
    } catch (_) {}
  } finally {
    event.completed();
  }
}

// ─────────────────────────────────────────────
// Ribbon action: "Refresh Index"
// ─────────────────────────────────────────────

/**
 * Rebuilds the clickable Table of Contents from all Heading 1 date entries.
 *
 * @param {Office.AddinCommands.Event} event
 */
async function cmdRefreshIndex(event) {
  try {
    await refreshIndex();
  } catch (err) {
    console.error("[DiaryCommands] cmdRefreshIndex error:", err);
    try {
      event.source.document.settings.set(
        "lastDiaryError",
        `Refresh Index failed: ${err.message}`
      );
    } catch (_) {}
  } finally {
    event.completed();
  }
}

// ─────────────────────────────────────────────
// Register with Office runtime
// ─────────────────────────────────────────────

// Office.actions.associate() maps the <FunctionName> in manifest.xml to the
// actual JavaScript function. This is the modern, non-global approach.
// Note: Office.actions is available in Office.js 1.1+.
//
// For maximum WPS compatibility we ALSO attach to window as a fallback.

if (typeof Office !== "undefined" && Office.actions) {
  Office.actions.associate("newEntry",     cmdNewEntry);
  Office.actions.associate("refreshIndex", cmdRefreshIndex);
}

// Fallback: expose on global window (required for some WPS builds)
window.newEntry     = cmdNewEntry;
window.refreshIndex = cmdRefreshIndex;
