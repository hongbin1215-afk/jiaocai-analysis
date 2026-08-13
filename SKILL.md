---
name: jiaocai-analysis
description: Analyze a school textbook-order source workbook and generate the two-sheet Chinese target workbook used for 教材清单整理, including student-ID sorting, per-student quantity and amount subtotals, textbook-category mapping, class/category payer counts and amounts, college totals, school totals, and reconciliation checks. Use when Codex receives an Excel 原表 with sheets such as “总表” and “教材类别” and must produce “学生汇总表” and “学院汇总表”, especially for 广西民族大学相思湖学院教材报订表.
---

# 教材清单分析

Use the bundled deterministic script instead of manually rebuilding the aggregation. Also apply the `spreadsheets` skill for dependency loading, workbook verification, output placement, and final file citation. The skill is self-contained except for the standard bundled spreadsheet runtime; do not copy machine-specific paths or test workbooks into the skill directory.

## Required workflow

1. Read [references/workflow.md](references/workflow.md) before processing a workbook.
2. Locate the source `.xlsx`. Prefer a file whose name starts with `原表-`; never use an existing `目标表-` as the data source. If multiple plausible source files remain, identify the correct one before writing.
3. Determine the cohort:
   - If all nonblank `专业班级` values share one two-digit prefix, let the script infer the grade, such as `25` → `2025级`.
   - If more than one prefix exists, obtain the intended cohort and pass `--class-prefix`; use `--all-grades` only when the user explicitly wants every cohort.
4. Load the bundled workspace dependencies. Create a conversation-specific writable working directory, place a `node_modules` junction there pointing to the loader-provided Node packages, and copy `scripts/jiaocai-analysis.mjs` into that directory. Run the copied script with the loader-provided Node executable. Start exactly one controlled process for an output path; if the command runner yields or times out while Node is still active, wait on that same PID instead of starting another process. Never let concurrent runs write the same workbook, audit, or preview directory.
5. Save the final workbook under `outputs/<unique_thread_id>/`. Pass a preview directory so the script renders both output sheets for visual QA.
6. Review the printed audit summary. Do not finalize if required columns are missing, a textbook is unmapped, the same student ID has conflicting identity/class data, formulas contain errors, or school totals fail reconciliation.
7. Inspect the rendered student head/tail and the full or split college summary. Fix material clipping or layout defects, rerun, and then cite only the final workbook.

## Command

```powershell
& '<loader-node.exe>' '.\jiaocai-analysis.mjs' `
  --input '<absolute-source.xlsx>' `
  --output '<absolute-output.xlsx>' `
  --audit '<absolute-audit.json>' `
  --preview-dir '<absolute-preview-directory>'
```

Optional arguments:

- `--class-prefix 25`: keep classes beginning with the specified prefix.
- `--grade 2025级`: override the inferred grade text used in titles.
- `--all-grades`: include all class prefixes; do not combine cohorts implicitly.
- `--student-title '...'` and `--college-title '...'`: override generated titles.
- `--college-order '学院甲|学院乙|学院丙'`: override the school-specific college order; unlisted colleges follow in Chinese sort order.

## Output contract

- Create exactly two sheets named `学生汇总表` and `学院汇总表`.
- Preserve source detail values except sequence numbers. After sorting by student ID, regenerate the first-column sequence as consecutive integers `1..N` across detail rows; leave subtotal and total rows blank in that column. Store student IDs as exact identifier text and verify long digit-only IDs display in full rather than scientific notation in both the workbook inspection and student-head preview.
- Sort student IDs as identifier text ascending, matching Excel A→Z behavior; keep each student's source row order stable.
- Put a subtotal row after each student and a final total row at the bottom.
- Count `实际缴纳人数` as distinct student IDs within each `学院 × 专业班级 × 教材类别` group. A student who orders two or more books in the same category contributes exactly 1 person to that category.
- Write verified payer counts as numeric values calculated by the script. Do not use `UNIQUE(FILTER(...))`, dynamic-array formulas, or other formulas whose recalculation may differ between Microsoft Excel and WPS. Keep amounts formula-driven where compatible, then reconcile both counts and amounts against the source before export.
- Treat `教材类别` as the only category-membership authority. Match each detail to exactly one listed textbook by normalized ISBN first and exact normalized book name second; never infer category membership from similar names, substrings, course names, or books merely observed in the detail sheet. If ISBN and book name point to different listed textbooks, stop with an error.
- Count the school-bottom `实际缴纳人数` as distinct student IDs across all selected detail rows. Never sum category counts for the school total when a student may order multiple categories; instead audit and list cross-category students separately.
- Write the school-bottom independent payer count as the script-verified numeric value as well; do not leave a dynamic-array formula that can change when the workbook is opened or recalculated.
- Calculate `收费标准·元/人` as the sum of the category's `折后价` values in `教材类别`.
- Sum actual source `总金额`; do not replace it with `收费标准 × 人数`. Report any difference as an incomplete/exception-order warning.
- Treat the current source as the sole source of truth. A previous target workbook is only a layout reference and may be stale.
- Recalculate every `学院 × 专业班级 × 教材类别` payer count and amount directly from mapped source rows and compare them with the generated cells. Stop instead of exporting if any group differs. Include a per-textbook mapping audit with source-row and distinct-student counts.
