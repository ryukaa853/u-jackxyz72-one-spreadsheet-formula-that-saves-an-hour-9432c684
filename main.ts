// One Spreadsheet Formula That Saves an Hour
//
// Chosen formula: a two-list reconciliation finder. Of 13 candidates
// (overdue-invoice chase list, frequency table, category totals, RSVP
// TEXTJOIN, email cleaner, XLOOKUP multi-column, SUMIFS rollup,
// TEXTSPLIT names, QUERY pivot, SCAN running balance, duplicate finder,
// domain extractor), this one wins because comparing two columns by eye
// is the most universal hour-long chore in any office, the formula is
// short enough to verify at a glance, every function is standard
// Excel 365, and the example result is stable forever (no TODAY()).
// Logic checked by simulation: A = INV-101,102,103,102,104 against
// B = INV-102,101,104 spills exactly INV-103; all-matched and
// blank-only inputs spill "All matched".

import { mkdirSync, renameSync, writeFileSync } from "node:fs";
import { join } from "node:path";

const ENTRY = `Find what's missing between two lists (Excel 365) - paste in D2:
=SORT(UNIQUE(FILTER(A2:A100,(A2:A100<>"")*ISNA(MATCH(A2:A100,B2:B100,0)),"All matched")))
Example - A = invoice IDs sent, B = IDs paid:
A2:A6: INV-101, INV-102, INV-103, INV-102, INV-104
B2:B4: INV-102, INV-101, INV-104
Result spills down from D2: INV-103
When to use: month-end chasing unpaid invoices, stock vs system, bank vs ledger. The hour of Ctrl+F-ing every ID becomes one glance; it re-runs itself as B grows. Swap A and B to find the reverse gaps.
Error checklist:
1. #SPILL! - something sits below D2; clear the cells it wants to spill into.
2. Text "103" never matches number 103 - format both columns the same way.
3. Trailing spaces from pasted data break matches - run TRIM on imports first.
4. Ranges ending at row 100 hide newer rows - extend both past your last row.
5. UNIQUE hides duplicates: a twice-sent ID is listed once, so check counts separately if that matters. Blanks in A are ignored.`;

// Gate: UTF-8 text of 1 to 1000 characters, not only white space.
const charCount = [...ENTRY].length;
if (charCount < 1 || charCount > 1000) {
  throw new Error(`entry must be 1-1000 characters, got ${charCount}`);
}
if (ENTRY.trim().length === 0) {
  throw new Error("entry must not be only whitespace");
}
for (const ch of ENTRY) {
  const code = ch.codePointAt(0) ?? 0;
  if ((code < 0x20 && ch !== "\n") || (code >= 0x7f && code <= 0x9f)) {
    throw new Error(
      `entry must not contain control character U+${code.toString(16).toUpperCase().padStart(4, "0")}`,
    );
  }
}

const outputDir = process.env.MAKEFUN_OUTPUT_DIR ?? "/output";
mkdirSync(outputDir, { recursive: true });

const entryPath = join(outputDir, "entry.txt");
const tempPath = join(outputDir, `.entry.txt.tmp-${process.pid}`);
try {
  writeFileSync(tempPath, ENTRY, "utf-8");
  renameSync(tempPath, entryPath);
} catch (err) {
  throw err;
}

console.log(`Wrote ${charCount} characters to ${entryPath}`);
