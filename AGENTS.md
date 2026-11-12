# AI instructions for Excel Certification Exam Prep

This file is for AI assistants working on this book only. The platform's general rules for writing chapters are in `tools/system-files/authoring-chapters.md` in the monorepo (also published at https://availabooks-system.pages.dev/authoring-chapters.md), and they apply here too. Where this file and that one disagree, this file wins for this book.

This file and `CLAUDE.md` are not published. The build reads only `chapters/`, `assessments/` and `images/`.

## About this book

**Title:** *Excel Certification Exam Prep*. **Subtitle:** *A Companion to Introduction to Excel*. (`config.json` has no subtitle field, so the subtitle is recorded here only.)

The book is an add-on to MyEducator's *Introduction to Excel*. Students use it for self-study after they finish that book; it isn't assigned as part of a class, so chapters aren't tied to weeks. *Introduction to Excel* covers the Excel material in the students' college course. This book adds what they need to sit for two Microsoft Office Specialist exams: **MO-210, Excel Associate (Microsoft 365 Apps)**, and **MO-211, Excel Expert (Microsoft 365 Apps)**.

**Assume students know Lessons 1–10 of *Introduction to Excel*** and cover only the gaps. Don't reteach what those lessons cover. Treat the rest of that book (Lessons 11–15 and Appendices A–H) as not covered. Lesson titles:

1. Excel Basics (includes AutoFill and the Series dialog box, inserting rows and columns, Format Painter, merge, wrap, indent, orientation, number formats, Freeze Panes, sorting and filtering; print options only point to Appendix A; no cell styles)
2. Formulas and Functions (relative, absolute and mixed references; SUM, COUNT, COUNTA, AVERAGE, MAX, MIN; PMT, RATE, NPER, EFFECT; no COUNTBLANK)
3. Boolean Logic and IF Functions (AND, OR, NOT, IF, nested IF)
4. Conditional and Reference Functions (COUNTIF, SUMIF and AVERAGEIF with one condition only; XLOOKUP, VLOOKUP, HLOOKUP; no -IFS functions, INDEX or MATCH)
5. Date, Time, and Text Functions (TODAY, NOW, DAY, MONTH, YEAR, WEEKDAY, WEEKNUM, HOUR, MINUTE, SECOND; LEN, SEARCH, LEFT, MID, RIGHT, UPPER, LOWER, PROPER, CONCAT, SUBSTITUTE; no TEXTJOIN)
6. Charting (column, bar, stacked column, pie and line charts; chart elements, titles, legends, data labels, Quick Layout)
7. Working with Tables (creating tables, filters, total row, structured references)
8. Conditional Formatting (built-in rules, data bars, color scales, icon sets, editing and clearing rules; no formula rules)
9. Modeling (references across worksheets; data validation: Allow types, input messages, Stop/Warning/Information alerts, removing rules; no Goal Seek or Scenario Manager)
10. Statistics (STDEV.S, STDEV.P, CONFIDENCE.NORM, CORREL, FORECAST)

These notes were checked against the book's DocBook export of 2026-08-06. Check that export, not memory, before saying a lesson covers a skill.

Chapters 1–7 prepare students for MO-210, and chapters 8–15 for MO-211. Chapters 7 and 15 are full practice exams.

**Objective sources.** The chapter plan was checked against Microsoft's MO-211 skills outline (linked from https://learn.microsoft.com/certifications/exams/mo-211) and Certiport's MO-210 objective-domain sheet (2022). Microsoft's MO-210 skills-outline link pointed to the wrong file in November 2026. Check current objectives before writing a chapter.

## How to treat AI in the book

AI appears in one way only: when a student misses a practice task (in the Practice section at the end of every content chapter, or in the practice exams in chapters 7 and 15), the book builds a prompt the student can paste into their own AI tool to ask why their answer was wrong. The prompt includes the task as worded, what the student did, and the correct result. The book gives no other rules or guidance about AI.

## Assessments: Simmy placeholders

Every practice section and both practice exams will be built with **Simmy**, the author's Excel simulation tool. Simmy holds all practice data and builds the "why did I miss this?" AI prompt. Until the author teaches an assistant how to write Simmy assessments, each assessment is a placeholder block that holds everything needed to build it later:

```markdown
::: {.simmy-placeholder #ch02-practice covers="MO-210 1.1 Import data; 1.2 Navigate within workbooks"}
**Simmy assessment goes here.** One-line description of what the assessment checks.

**Starting data.** Sheet name(s), then a pipe table (or a description, for things like a text file to import).

**Tasks.**

1. **Task wording, as the exam would word it (result, not command).**
   *Expected result:* what the workbook looks like when the task is done right.
   *Objective:* the exam objective it checks.
:::
```

- Find them all with `grep -rn "simmy-placeholder" chapters/`. The `#id` is `chNN-practice` for a chapter's Practice section, and `chNN-pNN` for each project in a practice exam.
- `covers` lists the exam objectives the block checks, using the domain and sub-objective names from the skills outlines.
- Task wording, starting data and expected results are the content to carry into Simmy. Don't drop any of them when converting.
- When converting, replace the whole block with the Simmy markup and keep the `#id`.

## Conventions

- Exam tasks describe the result, not the command or function name. Word practice tasks the same way.
- Every content chapter (2–6 and 8–14) ends with a `## Practice` section of exam-style tasks on that chapter's objectives.
