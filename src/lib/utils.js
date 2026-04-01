/**
 * utils.js — Shared constants, date helpers, and sanitization utilities
 * Diary Word Add-in  |  Office.js  |  WPS-compatible
 */

// ─────────────────────────────────────────────
// Constants
// ─────────────────────────────────────────────
export const CONSTANTS = {
  /** Content control tag that wraps the entire index block */
  INDEX_CC_TAG:   "DIARY_INDEX",
  INDEX_CC_TITLE: "Diary Index",

  /** Prefix for per-entry bookmark names */
  ENTRY_BM_PREFIX: "diary_entry_",

  /**
   * Canonical style name for diary headings (English Word / WPS).
   * Used when inserting paragraphs via insertParagraph().
   * OOXML insertion uses "Heading1" (the built-in style XML ID) instead.
   */
  HEADING_STYLE: "Heading 1",

  /**
   * Known locale-specific display names for the Heading 1 built-in style.
   * Used as a fallback when styleBuiltIn is unavailable (some WPS builds).
   * Word.Style.heading1 → styleBuiltIn value "heading1" (always English).
   */
  HEADING_STYLE_LOCALE_NAMES: [
    "Heading 1",   // English (Word / WPS EN)
    "标题 1",       // Simplified Chinese WPS
    "標題 1",       // Traditional Chinese
    "Titre 1",     // French
    "Überschrift 1", // German
    "Título 1",    // Spanish / Portuguese
    "Intestazione 1", // Italian
    "Кегль 1",     // Russian (some WPS builds)
  ],

  /** Entry count threshold that triggers the split-document warning */
  MAX_ENTRIES: 50,

  /** Regex that matches the diary date format YYYY/MM/DD */
  DATE_PATTERN: /^\d{4}\/\d{2}\/\d{2}$/,
};

// ─────────────────────────────────────────────
// Heading detection
// ─────────────────────────────────────────────

/**
 * Returns true if the paragraph is a "Heading 1" in any locale.
 *
 * Strategy (most-reliable first):
 *   1. styleBuiltIn === "heading1"  — locale-independent, Word.js 1.3+
 *   2. style name in HEADING_STYLE_LOCALE_NAMES — locale string fallback
 *
 * Requires that the paragraph was loaded with both "style" and "styleBuiltIn".
 *
 * @param {{ style: string, styleBuiltIn: string }} para  Word.Paragraph proxy
 * @returns {boolean}
 */
export function isHeadingOne(para) {
  // Word.Style.heading1 serialises to "heading1" — locale-independent.
  if (para.styleBuiltIn === "heading1") return true;

  // Fallback: display-name comparison for older WPS builds.
  const s = (para.style || "").trim();
  return CONSTANTS.HEADING_STYLE_LOCALE_NAMES.some(
    (name) => name.toLowerCase() === s.toLowerCase()
  );
}

// ─────────────────────────────────────────────
// Date helpers
// ─────────────────────────────────────────────

/**
 * Returns today's date formatted as "YYYY/MM/DD".
 * @param {Date} [date=new Date()]
 * @returns {string}
 */
export function formatDate(date = new Date()) {
  const yyyy = date.getFullYear();
  const mm   = String(date.getMonth() + 1).padStart(2, "0");
  const dd   = String(date.getDate()).padStart(2, "0");
  return `${yyyy}/${mm}/${dd}`;
}

/**
 * Parses a "YYYY/MM/DD" string into a JavaScript Date object.
 * @param {string} dateStr
 * @returns {Date}
 */
export function parseDate(dateStr) {
  const [year, month, day] = dateStr.trim().split("/").map(Number);
  return new Date(year, month - 1, day);
}

/**
 * Returns true if the trimmed text matches the diary date format YYYY/MM/DD.
 * @param {string} text
 * @returns {boolean}
 */
export function isDateHeading(text) {
  return CONSTANTS.DATE_PATTERN.test((text || "").trim());
}

/**
 * Sorts an array of entry descriptors in reverse chronological order (newest first).
 * @param {{ text: string, bookmarkName: string }[]} entries
 * @returns {{ text: string, bookmarkName: string }[]}
 */
export function sortEntriesReverse(entries) {
  return [...entries].sort((a, b) => parseDate(b.text) - parseDate(a.text));
}

// ─────────────────────────────────────────────
// Bookmark helpers
// ─────────────────────────────────────────────

/**
 * Converts a "YYYY/MM/DD" date string into a valid Word bookmark name.
 *
 * Rules for Word bookmark names:
 *   - Must start with a letter.
 *   - May contain only [A-Za-z0-9_].
 *   - Max 40 characters (practical limit; spec allows more).
 *
 * "2024/01/05"       → "diary_entry_20240105"
 * "2024/01/05" #2    → "diary_entry_20240105_2"
 *
 * @param {string} dateText  "YYYY/MM/DD"
 * @param {number} [suffix=0]  0 = first occurrence, 1 = second, …
 * @returns {string}
 */
export function dateToBookmarkName(dateText, suffix = 0) {
  const base = CONSTANTS.ENTRY_BM_PREFIX + dateText.replace(/\//g, "");
  return suffix > 0 ? `${base}_${suffix + 1}` : base;
}

/**
 * Produces a deterministic bookmark ID integer from a bookmark name.
 * Word internally renumbers bookmark IDs on save, so this only needs to be
 * unique within a single OOXML fragment — not document-wide.
 *
 * Range: 200 – 999999  (avoids low IDs that Word reserves).
 *
 * @param {string} name
 * @returns {number}
 */
export function bookmarkNameToId(name) {
  let h = 0;
  for (let i = 0; i < name.length; i++) {
    // FNV-1a-inspired hash, 32-bit
    h = Math.imul(31, h) + name.charCodeAt(i) | 0;
  }
  return (Math.abs(h) % 999800) + 200;
}

// ─────────────────────────────────────────────
// UI / notification helpers
// ─────────────────────────────────────────────

/**
 * Displays a transient status message in the task-pane status bar.
 * Falls back silently to console when the DOM is not available
 * (e.g. when called from commands.js).
 *
 * @param {string}  message
 * @param {"info"|"success"|"warn"|"error"} [level="info"]
 */
export function showStatus(message, level = "info") {
  if (typeof document === "undefined") {
    const fn = level === "error" ? "error" : level === "warn" ? "warn" : "log";
    console[fn](`[Diary] ${message}`);
    return;
  }

  const bar = document.getElementById("status-bar");
  if (!bar) return;

  const colors = {
    info:    "#0078d4",
    success: "#107c10",
    warn:    "#ca5010",
    error:   "#d13438",
  };

  bar.textContent   = message;
  bar.style.color   = colors[level] ?? colors.info;
  bar.style.opacity = "1";

  clearTimeout(bar._hideTimer);
  bar._hideTimer = setTimeout(() => { bar.style.opacity = "0"; }, 4500);
}
