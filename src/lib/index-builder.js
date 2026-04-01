/**
 * index-builder.js — Entry scanning, bookmark management, OOXML generation,
 * content-control upsert, and bookmark-based navigation.
 *
 * Diary Word Add-in  |  Office.js API ≥ 1.1 (core), 1.3 (styleBuiltIn)
 * WPS-compatible: API 1.4 calls wrapped in try/catch with text-search fallback.
 */

import {
  CONSTANTS,
  isHeadingOne,
  isDateHeading,
  dateToBookmarkName,
  bookmarkNameToId,
  sortEntriesReverse,
} from "./utils.js";

// ─────────────────────────────────────────────
// 1. Entry scanning
// ─────────────────────────────────────────────

/**
 * Scans the document body for Heading 1 paragraphs whose text is a valid
 * diary date (YYYY/MM/DD), returning them sorted newest-first.
 *
 * Loads both `style` (display name, API 1.1) and `styleBuiltIn` (enum value,
 * API 1.3) to support all locale variants of Heading 1 in Word and WPS.
 *
 * Also returns `_loadedParas` — the raw loaded paragraph array — so callers
 * can pass it to ensureHeadingBookmarks() and avoid a second round-trip.
 *
 * @param {Word.RequestContext} context
 * @returns {Promise<{
 *   entries: { text: string, bookmarkName: string, paragraphIndex: number }[],
 *   _loadedParas: Word.Paragraph[]
 * }>}
 */
export async function scanEntries(context) {
  const paragraphs = context.document.body.paragraphs;
  // Load style AND styleBuiltIn — required for locale-independent heading detection
  paragraphs.load("items/text,items/style,items/styleBuiltIn");
  await context.sync();

  const dateSeen = new Map(); // date string → occurrence count (for duplicate suffix)
  const entries  = [];

  paragraphs.items.forEach((para, idx) => {
    const raw = (para.text || "").trim();
    if (isHeadingOne(para) && isDateHeading(raw)) {
      const count  = dateSeen.get(raw) ?? 0;
      const bmName = dateToBookmarkName(raw, count);
      dateSeen.set(raw, count + 1);
      entries.push({ text: raw, bookmarkName: bmName, paragraphIndex: idx });
    }
  });

  return { entries: sortEntriesReverse(entries), _loadedParas: paragraphs.items };
}

// ─────────────────────────────────────────────
// 2. Bookmark management
// ─────────────────────────────────────────────

/**
 * Ensures every diary heading paragraph carries its named bookmark so that
 * the index hyperlinks (w:hyperlink/@w:anchor) can resolve correctly.
 *
 * Design:
 *   - Accepts the already-loaded paragraph items from scanEntries() to avoid
 *     a redundant paragraphs.load() / context.sync() round-trip.
 *   - `insertBookmark` is IDEMPOTENT: calling it with an existing name on the
 *     same (or a different) range just moves the bookmark — no duplicate error.
 *   - `Range.insertBookmark()` requires Word.js 1.4. On older WPS builds that
 *     lack it, the context.sync() will throw. We catch the error and warn,
 *     allowing navigation to fall back to the text-search strategy.
 *
 * @param {Word.RequestContext} context
 * @param {{ text: string, bookmarkName: string, paragraphIndex: number }[]} entries
 * @param {Word.Paragraph[]} [loadedParas]  Already-loaded paragraph items (optional optimisation)
 */
export async function ensureHeadingBookmarks(context, entries, loadedParas) {
  if (!entries.length) return;

  // Re-use already-loaded paragraph objects when provided (avoids extra round-trip).
  // Fall back to a fresh load when called in isolation.
  let parasByIdx;
  if (loadedParas && loadedParas.length > 0) {
    parasByIdx = new Map(loadedParas.map((p, i) => [i, p]));
  } else {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text,items/style,items/styleBuiltIn");
    await context.sync();
    parasByIdx = new Map(paragraphs.items.map((p, i) => [i, p]));
  }

  for (const entry of entries) {
    const para = parasByIdx.get(entry.paragraphIndex);
    if (!para) continue;
    // Queue the bookmark insertion — execution deferred to context.sync()
    para.getRange("Whole").insertBookmark(entry.bookmarkName);
  }

  try {
    await context.sync();
  } catch (err) {
    // insertBookmark unavailable (Word.js < 1.4 / some WPS builds).
    // In-document hyperlinks won't navigate, but task-pane text-search will.
    console.warn(
      "[DiaryIndex] insertBookmark not supported — index hyperlinks may be inert. " +
        "Task-pane navigation (text search) remains functional.",
      err.message
    );
  }
}

// ─────────────────────────────────────────────
// 3. New-entry OOXML builder
// ─────────────────────────────────────────────

/**
 * Builds an OOXML pkg:package string for a single Heading 1 paragraph that
 * has its bookmark embedded inline.
 *
 * Using OOXML instead of insertParagraph() + style assignment has two benefits:
 *   1. Style application is locale-independent: `w:val="Heading1"` references
 *      the built-in style XML ID, not the localised display name.
 *   2. The bookmark is included in the same operation, avoiding a separate
 *      insertBookmark() call (which requires API 1.4).
 *
 * The bookmark start/end uses a deterministic ID derived from the name so that
 * the start/end pair always matches. Word renumbers all IDs on save, so the
 * value only needs to be unique within this single OOXML fragment.
 *
 * @param {string} dateText      "YYYY/MM/DD"
 * @param {string} bookmarkName  e.g. "diary_entry_20240105"
 * @returns {string}             OOXML pkg:package XML
 */
export function buildNewEntryOoxml(dateText, bookmarkName) {
  const bmId  = bookmarkNameToId(bookmarkName);
  const text  = escapeXml(dateText);
  const bm    = escapeXml(bookmarkName);

  const body = `
    <w:p>
      <w:bookmarkStart w:id="${bmId}" w:name="${bm}"/>
      <w:pPr>
        <w:pStyle w:val="Heading1"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:noProof/></w:rPr>
        <w:t xml:space="preserve">${text}</w:t>
      </w:r>
      <w:bookmarkEnd w:id="${bmId}"/>
    </w:p>`;

  return buildOoxmlPackage(body);
}

// ─────────────────────────────────────────────
// 4. Index OOXML builder
// ─────────────────────────────────────────────

/**
 * Builds the full OOXML pkg:package for the index content control.
 *
 * Structure (top to bottom inside the content control):
 *   ┌─────────────────────────────────────────────┐
 *   │  📔 Diary Index               (bold title)  │
 *   │  N entries — sorted newest first (subtitle) │
 *   │  1. YYYY/MM/DD  ←── hyperlink to bookmark  │
 *   │  2. YYYY/MM/DD                               │
 *   │  …                                          │
 *   │  ──────────────────── (separator rule)      │
 *   └─────────────────────────────────────────────┘
 *
 * Each hyperlink uses `w:hyperlink/@w:anchor` to target the bookmark that
 * `ensureHeadingBookmarks` placed on the corresponding heading paragraph.
 * Clicking a link in Word / WPS scrolls to and selects that heading.
 *
 * @param {{ text: string, bookmarkName: string }[]} entries  newest-first
 * @returns {string}  OOXML pkg:package XML
 */
export function buildIndexOoxml(entries) {
  // ── Title ────────────────────────────────────────────────────────────
  const titlePara = `
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Normal"/>
        <w:spacing w:before="0" w:after="80"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/><w:bCs/>
          <w:sz w:val="32"/><w:szCs w:val="32"/>
          <w:color w:val="2E4057"/>
        </w:rPr>
        <w:t xml:space="preserve">&#x1F4D4; Diary Index</w:t>
      </w:r>
    </w:p>`;

  // ── Subtitle ─────────────────────────────────────────────────────────
  const n        = entries.length;
  const subtitle = escapeXml(
    `${n} ${n === 1 ? "entry" : "entries"} \u2014 sorted by date (newest first)`
  );
  const subtitlePara = `
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Normal"/>
        <w:spacing w:before="0" w:after="200"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:i/><w:iCs/>
          <w:sz w:val="18"/><w:szCs w:val="18"/>
          <w:color w:val="888888"/>
        </w:rPr>
        <w:t>${subtitle}</w:t>
      </w:r>
    </w:p>`;

  // ── Entry rows ───────────────────────────────────────────────────────
  // Each row: numbered prefix (plain text) + date (hyperlink to bookmark).
  // w:hyperlink/@w:anchor → same-document bookmark navigation (no r:id needed).
  const entryParas = entries
    .map((entry, i) => {
      const num  = escapeXml(`${i + 1}.\u00a0`); // non-breaking space after number
      const text = escapeXml(entry.text);
      const bm   = escapeXml(entry.bookmarkName);
      return `
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Normal"/>
        <w:ind w:left="400" w:hanging="400"/>
        <w:spacing w:before="0" w:after="80"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:sz w:val="20"/><w:szCs w:val="20"/>
          <w:color w:val="555555"/>
        </w:rPr>
        <w:t xml:space="preserve">${num}</w:t>
      </w:r>
      <w:hyperlink w:anchor="${bm}" w:history="1">
        <w:r>
          <w:rPr>
            <w:rStyle w:val="Hyperlink"/>
            <w:sz w:val="20"/><w:szCs w:val="20"/>
          </w:rPr>
          <w:t>${text}</w:t>
        </w:r>
      </w:hyperlink>
    </w:p>`;
    })
    .join("\n");

  // ── Separator rule ───────────────────────────────────────────────────
  const separatorPara = `
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Normal"/>
        <w:spacing w:before="160" w:after="320"/>
        <w:pBdr>
          <w:bottom w:val="single" w:sz="6" w:space="1" w:color="CCCCCC"/>
        </w:pBdr>
      </w:pPr>
      <w:r><w:t xml:space="preserve"> </w:t></w:r>
    </w:p>`;

  return buildOoxmlPackage(
    [titlePara, subtitlePara, entryParas, separatorPara].join("\n")
  );
}

// ─────────────────────────────────────────────
// 5. Content control upsert
// ─────────────────────────────────────────────

/**
 * Creates or atomically replaces the "DIARY_INDEX" content control at the
 * very beginning of the document body.
 *
 * First call (no existing CC):
 *   - Gets the body's start range.
 *   - Wraps it in a content control (tag = DIARY_INDEX).
 *   - Inserts the OOXML index into the empty control.
 *
 * Subsequent calls (CC exists):
 *   - Finds the CC by tag.
 *   - Clears its content.
 *   - Re-inserts the freshly generated OOXML.
 *
 * The CC uses appearance = "hidden" so its bounding box does not appear in
 * the printed document.
 *
 * @param {Word.RequestContext} context
 * @param {string}              ooxml    Output of buildIndexOoxml()
 */
export async function upsertIndexContentControl(context, ooxml) {
  const ccs = context.document.body.contentControls;
  ccs.load("items/tag");
  await context.sync();

  const existing = ccs.items.find((cc) => cc.tag === CONSTANTS.INDEX_CC_TAG);

  if (existing) {
    // ── Replace content atomically ───────────────────────────────────
    // `replace` is semantically correct and avoids residual empty-paragraph
    // artefacts that can appear when using `clear()` + `start`.
    existing.insertOoxml(ooxml, Word.InsertLocation.replace);
    await context.sync();
  } else {
    // ── First-time: create CC at document start ──────────────────────
    const startRange = context.document.body.getRange("Start");
    const cc         = startRange.insertContentControl();

    cc.tag          = CONSTANTS.INDEX_CC_TAG;
    cc.title        = CONSTANTS.INDEX_CC_TITLE;
    cc.appearance   = Word.ContentControlAppearance.hidden;
    cc.cannotDelete = false;
    cc.cannotEdit   = false;
    await context.sync();

    cc.insertOoxml(ooxml, Word.InsertLocation.start);
    await context.sync();
  }
}

// ─────────────────────────────────────────────
// 6. Navigation
// ─────────────────────────────────────────────

/**
 * Scrolls to and selects a diary entry by date.
 *
 * Two strategies, attempted in order:
 *
 *   Strategy A — Bookmark navigation (Word.js 1.4 / modern WPS)
 *     Uses `document.bookmarks.getItemOrNullObject(name)` to locate the exact
 *     heading bookmark, then calls `range.select()`. Precise and instant.
 *
 *   Strategy B — Text search (Word.js 1.1 — universal fallback)
 *     Uses `body.search(dateText)` to find the first occurrence of the date
 *     string in the document, then selects it. Works even when no bookmark
 *     exists. Note: will also match the date inside the index content control,
 *     but `matchWholeWord: true` and the presence of only one heading with that
 *     text makes false positives extremely unlikely.
 *
 * @param {Word.RequestContext} context
 * @param {string}              dateText      "YYYY/MM/DD"
 * @param {string}              [bookmarkName]  pre-computed bookmark name
 * @returns {Promise<{ method: "bookmark"|"search" }>}
 * @throws {Error} if the entry text is not found via either strategy
 */
export async function navigateToEntry(context, dateText, bookmarkName) {
  const trimmed = (dateText || "").trim();

  // ── Strategy A: Bookmark ──────────────────────────────────────────────
  if (bookmarkName) {
    try {
      const bm = context.document.bookmarks.getItemOrNullObject(bookmarkName);
      bm.load("isNullObject");
      await context.sync();

      if (!bm.isNullObject) {
        bm.getRange().select();
        await context.sync();
        return { method: "bookmark" };
      }
      // Bookmark not found in document — fall through to text search
    } catch (_) {
      // document.bookmarks API not available (Word.js < 1.4 / WPS)
      // Fall through to text search
    }
  }

  // ── Strategy B: Text search ───────────────────────────────────────────
  const results = context.document.body.search(trimmed, {
    matchCase:       true,
    matchWholeWord:  false,
  });
  results.load("items");
  await context.sync();

  if (results.items.length === 0) {
    throw new Error(
      `Entry "${trimmed}" not found. ` +
      "It may have been deleted or its date text may have been edited."
    );
  }

  // When there is only one result, select it directly.
  if (results.items.length === 1) {
    results.items[0].select();
    await context.sync();
    return { method: "search" };
  }

  // Multiple results: the index CC also contains each date as hyperlink text,
  // so we prefer the result whose containing paragraph is styled as Heading 1.
  // We must load paragraph style data BEFORE reading it — proxy objects are
  // not populated until after context.sync().
  results.items.forEach((r) =>
    r.paragraphs.load("items/style,items/styleBuiltIn")
  );
  await context.sync(); // ← populate paragraph style data for all results

  const headingResult = results.items.find((r) => {
    const paras = r.paragraphs.items;
    return paras.length > 0 && isHeadingOne(paras[0]);
  });

  const target = headingResult ?? results.items[0];
  target.select();
  await context.sync();
  return { method: "search" };
}

// ─────────────────────────────────────────────
// 7. Entry range helper
// ─────────────────────────────────────────────

/**
 * Finds the document range that encompasses a complete diary entry:
 * the date heading paragraph plus all following non-heading paragraphs,
 * up to (but not including) the next date heading.
 *
 * Used by deleteEntry() to delete the full entry block in one operation.
 *
 * @param {Word.RequestContext} context
 * @param {string}              dateText  "YYYY/MM/DD"
 * @returns {Promise<Word.Range|null>}  null if the entry is not found
 */
export async function getEntryRange(context, dateText) {
  const trimmed    = (dateText || "").trim();
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load("items/text,items/style,items/styleBuiltIn");
  await context.sync();

  const items = paragraphs.items;

  // Locate the heading paragraph for this date
  let headingIdx = -1;
  for (let i = 0; i < items.length; i++) {
    if (isHeadingOne(items[i]) && items[i].text.trim() === trimmed) {
      headingIdx = i;
      break;
    }
  }

  if (headingIdx === -1) return null;

  // Walk forward until we hit another date heading (or end of document)
  let endIdx = headingIdx;
  for (let i = headingIdx + 1; i < items.length; i++) {
    if (isHeadingOne(items[i]) && isDateHeading(items[i].text.trim())) break;
    endIdx = i;
  }

  // Build a single range from the start of the heading to the end of the
  // last body paragraph (inclusive). Range.expandTo() is API 1.1.
  const startRange = items[headingIdx].getRange("Start");
  const endRange   = items[endIdx].getRange("End");
  return startRange.expandTo(endRange);
}

// ─────────────────────────────────────────────
// Internal helpers
// ─────────────────────────────────────────────

/**
 * XML-escapes a string for safe embedding in OOXML attribute values and text.
 * @param {string} str
 * @returns {string}
 */
function escapeXml(str) {
  return String(str)
    .replace(/&/g,  "&amp;")
    .replace(/</g,  "&lt;")
    .replace(/>/g,  "&gt;")
    .replace(/"/g,  "&quot;")
    .replace(/'/g,  "&apos;");
}

/**
 * Wraps `<w:p>…</w:p>` body content in the Office Open XML pkg:package
 * envelope required by Word.js / WPS insertOoxml() calls.
 *
 * All necessary namespace declarations are provided on `<w:document>` so that
 * child elements (including `<w:hyperlink>` and `<w:bookmarkStart>`) can
 * reference them without re-declaration.
 *
 * @param {string} bodyContent  One or more `<w:p>` elements
 * @returns {string}
 */
function buildOoxmlPackage(bodyContent) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part
    pkg:name="/_rels/.rels"
    pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"
    pkg:padding="512">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship
          Id="rId1"
          Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
          Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part
    pkg:name="/word/document.xml"
    pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document
        xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
        <w:body>
          ${bodyContent}
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
}
