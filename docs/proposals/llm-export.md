# Proposal: Export for AI review

Status: built (Audit > Export for AI; code in src/Chexcel/Export/). This was the proposal; "Built" at the end says what was decided.

## Goal

A command that writes the open workbook to one text file the user can give to an LLM (outside Chexcel) to review the
model or reconcile it with another version. Chexcel only produces the file. Nothing is sent anywhere.

## How others have done it

| Approach | What it is | Good | Bad |
|---|---|---|---|
| Plain text / CSV dump | Each sheet as rows of values | Simple | Usually loses formulas (cached values only), loses layout, very large |
| Cell-by-cell dump | `address \| formula \| value` for every cell | Complete, keeps formulas | Every copied formula repeated; huge on real models (see tests) |
| Markdown tables | Sheets as tables | Readable for small data sheets | Wide time-series models break up; formulas lost |
| Compressed encodings (research) | Keep structural "anchor" rows and columns, drop repetitive ones, index cells by value, aggregate by number format | Big token savings (one paper reports ~96%) | Built for tables and Q&A, not formula review |
| Formula-aware abstraction (research) | Group ranges by position, type and **R1C1 formula pattern**, with a few boundary values | Cuts tokens and improves accuracy; R1C1 pattern = "same formula copied" | Needs exceptions, names and arrays handled separately |
| Convert to Python | Deterministic converters, or an LLM rewriting the model as code | Code can be run and tested | Function coverage gaps, loses labels and layout, and the translation itself can introduce or hide errors |
| Map, then drill in | Send a sheet map first; a tool-using LLM fetches ranges it needs | Scales to any size | Needs a live connection to the workbook, which this feature deliberately doesn't have |

Sources: SpreadsheetLLM (arXiv 2407.09025, EMNLP 2024); A Compact Formula-Aware Spreadsheet Abstraction for LLMs
(arXiv 2611.03705); FinSheet-Bench (arXiv 2603.07316); spreadsheet-smell work using R1C1 copy-equivalence (arXiv 1810.04542).

## Tests

A prototype (`test/scratch/llmexport.ps1`) wrote two files from the same workbook:

- **naive**: every non-empty cell as address, formula and value.
- **digest**: one entry per line item, with formulas copied across the row shown once, references labelled with the
  row they point to, values listed by timeline year, and pattern breaks marked.

**Demo model** (3 sheets, 112 formulas), with three typical errors planted: a typed-in 2,500 in one year of Revenue,
a tax rate typed into one year's formula, and one year of cash flow that leaves out capex.

| | naive | digest |
|---|---|---|
| Size | ~1,350 tokens | ~1,300 tokens (without the Flags list) |
| Blind review by a separate LLM | found all 3 | found all 3 |

Both reviewers also traced the knock-on effect (cumulative cash about 142 too low) and raised the same design points.
On a model this small the format makes no real difference: the LLM can read every cell. Deterministic flags still
add value, since they don't depend on the LLM noticing.

**Large workbook** (41 sheets, 289,164 formulas):

| | Size |
|---|---|
| naive | ~6.3 million tokens (far beyond any LLM's context) |
| prototype digest (row grouping only, all values) | ~1.2 million tokens (63% of it value lists) |
| distinct formula patterns | 8 |
| Chexcel's own formula groups (copied blocks, both directions) | 922 |
| estimated digest from those 922 groups, summary values | ~35,000 tokens |

So the format matters on real models. Grouping copied formulas in both directions and keeping value lists short is
what makes a large model fit.

## Recommended approach

**Principle: mechanical, not smart.** It must work on any spreadsheet, not just time-series models with labels on the
left. So the export guesses nothing about layout:

- no row labels, units or timelines are inferred;
- text cells are passed through where they are, and the LLM reads the labels itself, which it does well;
- everything Chexcel adds is a fact it can check exactly: cell types, copied-formula blocks, values and mechanical flags.

The prototype's labels and year headers were useful on the demo model, but they would mislead on sheets laid out
differently: column-oriented calculations, labels above the data, data tables, dashboards, or several blocks on one sheet.

**Command:** Chexcel → Export for AI review. It writes `<workbook> - AI review.md` (UTF-8 Markdown) next to the
workbook, or to a chosen folder. Options:

- **Scope:** workbook, this sheet, or the selection.
- **Values:** summary (default), all, or none.
- **Size target:** warns and offers to drop values or split by sheet if the estimate is over a limit (default 150k tokens).

**File layout:**

1. **Reading guide and suggested prompt.** A short paragraph on how to read the file, plus a ready-made prompt the
   user can edit.
2. **Workbook map.** Sheets (visible or hidden, used range), defined names with what they refer to, tables, external
   links, calculation mode, error count. Facts only.
3. **Each sheet, in grid order (row by row):**
   - **Text cells** as they are, with their addresses.
   - **Formulas** grouped into copied blocks by R1C1 pattern, in either direction. Each block is shown once: its range,
     then the first cell's formula. The cells inside a block's range that hold something different are listed under it.
   - **Typed-in numbers:** single cells listed; large rectangular blocks summarised (range, count, min, max, total,
     first and last few rows) under the values option.
   - **Formula values** per the values option. Summary gives each block's first and last value, min and max.
4. **Flags.** Mechanical only, stated as "for the reviewer to confirm":
   - a cell inside a copied block's range with a different formula, or a typed-in value;
   - numbers typed into formulas (other than 0, 1 and similar);
   - error values;
   - formulas referring to empty cells;
   - inputs nothing uses (from the dependency index);
   - IFERROR / IFNA around a formula;
   - circular references;
   - external links;
   - hidden rows, columns or sheets holding formulas.
5. **Reconciliation (optional).** A second version's Compare results as a change list: cell, before, after, formula
   or value change. Compare aligns inserted and deleted rows, which is also mechanical.

Every item carries its `Sheet!Cell` address, so whatever the LLM says can be checked in Excel.

**What Chexcel already has for this:**

- the dependency index (copied-formula blocks, precedents and dependents, used-by counts);
- the cell classifier (input, formula, sheet link, external, hardcoded);
- Compare.

Row labels, unit and timeline detection are not used by the export. They stay in the explorer and SuperFind, where a
wrong guess is visible and harmless.

**Not recommended as the main format: Python.**

- It can't represent every Excel function faithfully, and it drops the layout and text reviewers rely on.
- A wrong translation looks like a model error.
- It could come later as an optional appendix.

## Open questions

- Default values detail: summary, or all values for models under the size target?
- Should the file include cell formatting cues (font or fill colour, number format per block)? These are facts, not
  guesses. Both test reviewers said they missed them, and colour conventions are how many models mark inputs.
- Reconciliation: in the first version, or later?
- Prototype issue to fix in the real build: sheet sizes were reported as the used-range size, not its extent (an LLM
  noticed the mismatch).

## Built

- Generic, not review-specific: the file only describes the spreadsheet, for an LLM to read for any task (questions,
  reviews, reconciliations). No suggested prompt; the file is not meant for people. Named "<book> - for AI.md".
- The mechanical flags are an optional "Notes" section, worded as facts rather than findings.
- Values default: summary. Number formats are shown (as facts, in brackets); font and fill colours are not, yet.
- Sheet sizes are given as the used range's address (e.g. B2:J15), not a cell count.
- Reconciliation is left for later: export both versions, or use Compare first.
- Formula blocks are cells side by side or one above the other with the same R1C1 formula. A cell typed over a
  copied formula splits the block, so the listing reads block, odd cell, block, and the odd cell is also flagged.
- A formula that matches a neighbour along its row is not checked against the rows above and below (rows there
  often share a formula by chance, e.g. two "sum of the two rows above" totals).
