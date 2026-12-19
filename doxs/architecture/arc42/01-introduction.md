# 1. Introduction and Goals

> The system-wide view of the document workflow (all four repositories)
> is documented in findethedox: [arc42](https://github.com/cndrbrbr/findethedox/tree/main/doxs/architecture/arc42) and
> [ADRs](https://github.com/cndrbrbr/findethedox/tree/main/doxs/architecture/adr) (added by findethedox PR #4). This folder documents
> only this repository and references the system documentation instead of
> copying it.

## 1.1 Purpose

exportPowerpointSlides searches a folder tree for PowerPoint decks and, per
deck, exports every slide as PNG and the slide texts and speaker notes as text
files. The text files are indexed by allmydox (step ② of the workflow).

| ID | Requirement | Status |
|---|---|---|
| P1 | Recursive search for `.pptx`, `.pptm`, `.ppt` | As-is |
| P2 | One PNG per slide (1920×1080) named after the slide title | As-is |
| P3 | `Alle_Folientexte.txt` with all slide texts, `Alle_Notizen.txt` with notes | As-is |
| P4 | GUI with source/target folder and live log | As-is |
| P5 | Headless command-line mode with machine-readable progress | **Target (I1)** |
| P6 | Stable output folder per deck; unchanged decks skipped | **Target (I1)** |

## 1.2 Quality goals

1. Robustness – a broken deck never stops the batch.
2. Idempotency – re-running on unchanged decks produces no new content (target).
3. Image quality – PNG export through PowerPoint itself.

## 1.3 Stakeholders

Owner/developer (cndrbrbr); users exporting decks; the findethedox
orchestrator (target) as a programmatic caller.
