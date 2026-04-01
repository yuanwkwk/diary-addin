/**
 * diary-core.js — Public diary operations called by ribbon buttons and the task pane.
 *
 * Every exported function wraps its logic in Word.run() so callers do not need
 * to manage a request context.
 *
 * Diary Word Add-in  |  Office.js API ≥ 1.1  |  WPS-compatible
 */

import {
  CONSTANTS,
  formatDate,
  isDateHeading,
  isHeadingOne,
  dateToBookmarkName,
  sortEntriesReverse,
  showStatus,
} from "./utils.js";

import {
  scanEntries,
  ensureHeadingBookmarks,
  buildNewEntryOoxml,
  buildIndexOoxml,
  upsertIndexContentControl,
  navigateToEntry  as navigateToEntryImpl,
  getEntryRange,
} from "./index-builder.js";

// ─────────────────────────────────────────────
// Concurrency guard
// ─────────────────────────────────────────────

/**
 * Prevents two "New Entry" operations from racing if the user clicks the
 * ribbon button or task-pane button twice in quick succession.
 * (A second click while the first Word.run() is still running would use stale
 * duplicate-count data and assign the same bookmark name twice.)
 */
let _addingEntry = false;

// ─────────────────────────────────────────────
// 1. Add new entry
// ─────────────────────────────────────────────

/**
 * Inserts a new diary entry at the end of the document.
 *
 * Steps:
 *   1. Compute today's date as "YYYY/MM/DD".
 *   2. Scan for duplicate dates — prompt user before proceeding.
 *   3. Insert a Heading 1 paragraph via OOXML (locale-independent style
 *      application; bookmark embedded in the same fragment).
 *   4. Append a blank "Normal" paragraph and move the cursor there.
 *   5. Show an over-limit warning when entries exceed MAX_ENTRIES.
 */
export async function addNewEntry() {
  if (_addingEntry) {
    showStatus("Already adding an entry — please wait.", "warn");
    return;
  }
  _addingEntry = true;

  try {
    await Word.run(async (context) => {
      const today = formatDate();
      const body  = context.document.body;

      // ── Duplicate check ───────────────────────────────────────────────
      const { entries: existing } = await scanEntries(context);
      const dupeCount = existing.filter((e) => e.text === today).length;

      if (dupeCount > 0 && !(await confirmDuplicate(today))) return;

      const bmName = dateToBookmarkName(today, dupeCount);

      // ── Insert Heading 1 + bookmark via OOXML ─────────────────────────
      // Using OOXML instead of insertParagraph() + style assignment:
      //   • "Heading1" is the built-in XML style ID — locale-independent.
      //   • The bookmark is embedded, so we don't need a separate
      //     insertBookmark() call (which requires Word.js 1.4).
      const headingOoxml = buildNewEntryOoxml(today, bmName);
      body.insertOoxml(headingOoxml, Word.InsertLocation.end);

      // ── Append blank writing paragraph ───────────────────────────────
      // Both insertOoxml and insertParagraph are queued before the sync,
      // guaranteeing the empty paragraph appears after the heading.
      const writePara = body.insertParagraph("", Word.InsertLocation.end);
      writePara.style = "Normal"; // "Normal" is universal across all locales
      await context.sync();

      // ── Move cursor to the writing paragraph ─────────────────────────
      writePara.getRange("End").select();
      await context.sync();

      // ── Auto-refresh index ────────────────────────────────────────────
      // Re-scan now that the new entry is in the document, then rebuild the
      // index content control in the same Word.run() to avoid a second round-trip.
      const { entries: allEntries, _loadedParas: allParas } = await scanEntries(context);
      await ensureHeadingBookmarks(context, allEntries, allParas);
      const indexOoxml = buildIndexOoxml(allEntries);
      await upsertIndexContentControl(context, indexOoxml);

      // ── Entry-count warning ───────────────────────────────────────────
      const total = allEntries.length;
      if (total > CONSTANTS.MAX_ENTRIES) {
        showStatus(
          `⚠️ ${total} entries — consider splitting this file by month or year.`,
          "warn"
        );
      } else {
        showStatus(`✅ Entry added: ${today}`, "success");
      }
    });
  } catch (err) {
    console.error("[DiaryCore] addNewEntry failed:", err);
    showStatus(`Error adding entry: ${err.message}`, "error");
    throw err;
  } finally {
    _addingEntry = false;
  }
}

// ─────────────────────────────────────────────
// 2. Refresh index
// ─────────────────────────────────────────────

/**
 * Rebuilds the clickable Table of Contents at the top of the document.
 *
 * Steps:
 *   1. Scan all Heading 1 date paragraphs (newest-first).
 *   2. Pass the already-loaded paragraph list to ensureHeadingBookmarks()
 *      so the function can skip its own redundant paragraphs.load().
 *   3. Generate OOXML for the index with w:hyperlink/@w:anchor links.
 *   4. Create or atomically replace the DIARY_INDEX content control.
 */
export async function refreshIndex() {
  try {
    await Word.run(async (context) => {
      showStatus("🔄 Scanning entries…", "info");

      // scanEntries returns both the sorted entry list AND the loaded para
      // items so ensureHeadingBookmarks can skip a second round-trip.
      const { entries, _loadedParas } = await scanEntries(context);

      if (entries.length === 0) {
        showStatus("ℹ️ No diary entries found. Add a New Entry first.", "warn");
        return;
      }

      await ensureHeadingBookmarks(context, entries, _loadedParas);

      const ooxml = buildIndexOoxml(entries);
      await upsertIndexContentControl(context, ooxml);

      const n = entries.length;
      if (n > CONSTANTS.MAX_ENTRIES) {
        showStatus(
          `⚠️ Index rebuilt (${n} entries). Consider splitting by month/year.`,
          "warn"
        );
      } else {
        showStatus(`✅ Index rebuilt — ${n} entr${n === 1 ? "y" : "ies"} found.`, "success");
      }
    });
  } catch (err) {
    console.error("[DiaryCore] refreshIndex failed:", err);
    showStatus(`Error refreshing index: ${err.message}`, "error");
    throw err;
  }
}

// ─────────────────────────────────────────────
// 3. Navigate to entry
// ─────────────────────────────────────────────

/**
 * Scrolls to and selects the heading paragraph for a given diary date.
 *
 * Internally tries two strategies:
 *   A) Bookmark navigation — fast and precise (Word.js 1.4+).
 *   B) Text-search fallback — universal (Word.js 1.1+).
 *
 * The status bar reports which strategy succeeded.
 *
 * @param {string} dateText      "YYYY/MM/DD"
 * @param {string} [bookmarkName]  Pre-computed bookmark name (optional but recommended)
 */
export async function navigateToEntry(dateText, bookmarkName) {
  const trimmed = (dateText || "").trim();
  if (!isDateHeading(trimmed)) {
    showStatus(`Invalid date format: "${trimmed}"`, "error");
    return;
  }

  try {
    await Word.run(async (context) => {
      const result = await navigateToEntryImpl(context, trimmed, bookmarkName);
      showStatus(
        `📍 Jumped to ${trimmed}${result.method === "search" ? " (text search)" : ""}`,
        "success"
      );
    });
  } catch (err) {
    console.error("[DiaryCore] navigateToEntry failed:", err);
    showStatus(`Navigation failed: ${err.message}`, "error");
    throw err;
  }
}

// ─────────────────────────────────────────────
// 4. Delete entry
// ─────────────────────────────────────────────

/**
 * Permanently removes a diary entry from the document.
 *
 * Deletes the heading paragraph and all immediately-following non-heading
 * paragraphs (the entry's body) up to — but not including — the next date
 * heading. The bookmark associated with the heading is automatically removed
 * when the paragraph is deleted.
 *
 * Edge-case guard: if the computed range would delete every paragraph in the
 * document (i.e. this is the only entry), we leave the final empty paragraph
 * intact because Word requires at least one paragraph to exist.
 *
 * @param {string} dateText  "YYYY/MM/DD"
 * @throws {Error} if the entry is not found
 */
export async function deleteEntry(dateText) {
  const trimmed = (dateText || "").trim();
  if (!isDateHeading(trimmed)) {
    throw new Error(`"${trimmed}" is not a valid diary date (expected YYYY/MM/DD)`);
  }

  try {
    await Word.run(async (context) => {
      // Load paragraph count before computing the range so we can detect the
      // last-paragraph edge case without an extra round-trip.
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      paragraphs.load("count");
      const entryRange = await getEntryRange(context, trimmed);
      await context.sync(); // resolves both paragraphs.count and entryRange proxy

      if (!entryRange) {
        throw new Error(
          `Entry "${trimmed}" was not found in the document. ` +
          "It may already have been deleted or its heading text was changed."
        );
      }

      // Guard: if this is the only paragraph (or the range covers the entire
      // body), insert a fresh empty paragraph first so Word doesn't complain.
      if (paragraphs.count <= 2) {
        // ≤ 2 paragraphs means heading + at most one body para — the document
        // would become empty after deletion. Insert a survivor paragraph.
        body.insertParagraph("", Word.InsertLocation.end);
        await context.sync();
      }

      entryRange.delete();
      await context.sync();

      showStatus(`🗑️ Deleted: ${trimmed}`, "info");
    });
  } catch (err) {
    console.error("[DiaryCore] deleteEntry failed:", err);
    showStatus(`Error deleting entry: ${err.message}`, "error");
    throw err;
  }
}

// ─────────────────────────────────────────────
// 5. Document statistics
// ─────────────────────────────────────────────

/**
 * Returns statistics about the current diary document.
 * Used by the task-pane statistics panel.
 *
 * @returns {Promise<{
 *   entryCount: number,
 *   overLimit:  boolean,
 *   entries:    { text: string, bookmarkName: string }[],
 *   wordCount:  number,
 * }>}
 */
export async function getStats() {
  return Word.run(async (context) => {
    const body       = context.document.body;
    const paragraphs = body.paragraphs;

    // Batch both property loads into a single round-trip.
    paragraphs.load("items/text,items/style,items/styleBuiltIn");
    body.load("text");
    await context.sync();

    // Inline entry scan — avoids a second round-trip that scanEntries() would cause
    // (it calls paragraphs.load + context.sync internally).
    const dateSeen  = new Map();
    const rawEntries = [];
    paragraphs.items.forEach((para, idx) => {
      const raw = (para.text || "").trim();
      if (isHeadingOne(para) && isDateHeading(raw)) {
        const count = dateSeen.get(raw) ?? 0;
        dateSeen.set(raw, count + 1);
        rawEntries.push({
          text:          raw,
          bookmarkName:  dateToBookmarkName(raw, count),
          paragraphIndex: idx,
        });
      }
    });

    const entries   = sortEntriesReverse(rawEntries);
    const wordCount = body.text.trim().split(/\s+/).filter(Boolean).length;

    return {
      entryCount: entries.length,
      overLimit:  entries.length > CONSTANTS.MAX_ENTRIES,
      entries,
      wordCount,
    };
  });
}

// ─────────────────────────────────────────────
// Internal helpers
// ─────────────────────────────────────────────

/**
 * Shows a browser confirmation dialog when the user attempts to add a second
 * entry for the same date. Returns true (proceed) or false (cancel).
 * Falls back to true in non-DOM contexts (commands.js, test runners).
 *
 * @param {string} dateStr
 * @returns {Promise<boolean>}
 */
async function confirmDuplicate(dateStr) {
  if (typeof window === "undefined" || typeof window.confirm !== "function") {
    return true;
  }
  return window.confirm(
    `An entry for ${dateStr} already exists.\n\nAdd another entry for the same date?`
  );
}
