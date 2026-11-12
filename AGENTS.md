# AI instructions for Excel Certification Exam Prep

This file is for AI assistants working on this book only. The platform's general rules for writing chapters are in `tools/system-files/authoring-chapters.md` in the monorepo (also published at https://availabooks-system.pages.dev/authoring-chapters.md), and they apply here too. Where this file and that one disagree, this file wins for this book.

This file and `CLAUDE.md` are not published. The build reads only `chapters/`, `assessments/` and `images/`.

## About this book

**Title:** *Excel Certification Exam Prep*. **Subtitle:** *A Companion to Introduction to Excel*. (`config.json` has no subtitle field, so the subtitle is recorded here only.)

The book is an add-on to MyEducator's *Introduction to Excel*. Students use it for self-study after they finish that book; it isn't assigned as part of a class, so chapters aren't tied to weeks. *Introduction to Excel* covers the Excel material in the students' college course. This book adds what they need to sit for two Microsoft Office Specialist exams: **MO-210, Excel Associate (Microsoft 365 Apps)**, and **MO-211, Excel Expert (Microsoft 365 Apps)**.

**Assume students know Lessons 1–10 of *Introduction to Excel*** and cover only the gaps. Don't reteach what those lessons cover. Treat the rest of that book (Lessons 11–15 and Appendices A–H) as not covered. Lesson titles:

1. Excel Basics
2. Formulas and Functions (includes PMT and NPER)
3. Boolean Logic and IF Functions
4. Conditional and Reference Functions (includes XLOOKUP)
5. Date, Time, and Text Functions (includes CONCAT and TEXTJOIN)
6. Charting
7. Working with Tables
8. Conditional Formatting
9. Modeling (does not include Goal Seek or Scenario Manager)
10. Statistics

Chapters 1–7 prepare students for MO-210, and chapters 8–15 for MO-211. Chapters 7 and 15 are full practice exams.

**Objective sources.** The chapter plan was checked against Microsoft's MO-211 skills outline (linked from https://learn.microsoft.com/certifications/exams/mo-211) and Certiport's MO-210 objective-domain sheet (2022). Microsoft's MO-210 skills-outline link pointed to the wrong file in November 2026. Check current objectives before writing a chapter.

## How to treat AI in the book

AI appears in one way only: when a student misses a practice task (in the Practice section at the end of every content chapter, or in the practice exams in chapters 7 and 15), the book builds a prompt the student can paste into their own AI tool to ask why their answer was wrong. The prompt includes the task as worded, what the student did, and the correct result. The book gives no other rules or guidance about AI.

## Conventions

- Exam tasks describe the result, not the command or function name. Word practice tasks the same way.
- Every content chapter (2–6 and 8–14) ends with a `## Practice` section of exam-style tasks on that chapter's objectives.
