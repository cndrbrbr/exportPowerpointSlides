# I1 – Headless CLI and stable output folders (exportPowerpointSlides)

**Status:** Proposal – awaiting developer approval. No code changed.
System plan: findethedox `doxs/architecture/plan/orchestrator-implementation-plan.md`, increment I1.
ADRs: findethedox ADR-002 (CLI contract), ADR-003 (deterministic paths) – *Accepted* (2026-12-19).
Decisions: Q3 replace timestamped folders, Q4 `exporter` canonical, Q5 pytest + GitHub Actions.

## 1. Changes

| # | Change | Files |
|---|---|---|
| 1 | Move all non-GUI functions of `exporter` into a new module; add `export_tree(src, out, *, png=True, legacy_names=False, prune=False, timeout_s=600, on_event)` | new `pptx_export.py` |
| 2 | CLI: `python pptx_export.py --src DIR --out DIR [--no-png] [--legacy-names] [--prune] [--timeout SEC] [--jsonl] [--version]` | `pptx_export.py` |
| 3 | Output folder `<out>/<path of deck folder relative to src>/<sanitised stem>/`; work in `<folder>.tmp`, then replace; `manifest.json` (source, mtime, size, tool, tool_version, produced) | `pptx_export.py` |
| 4 | Skip a deck when the manifest matches (mtime, size, tool_version) | `pptx_export.py` |
| 5 | `--prune`: delete output folders that have a manifest whose source no longer exists (only folders with a manifest, never other files) | `pptx_export.py` |
| 6 | `.ppt`: texts, titles and notes read through PowerPoint COM instead of python-pptx (T-P3) | `pptx_export.py` |
| 7 | `Alle_Notizen.txt` only when notes exist (T-P4, matches README) | `pptx_export.py` |
| 8 | Timeout per deck: the PowerPoint export runs in a child process; on timeout the child and its `POWERPNT.EXE` are ended (T-P5) | `pptx_export.py` |
| 9 | Rename `exporter` → `exporter.py` (GUI only, calls `export_tree`); delete `exporterpy3.13.5.py` | `exporter.py`, removed file |
| 10 | `--legacy-names`: old `<timestamp>_<deck>` folders, no manifest, no skipping | `pptx_export.py` |
| 11 | README: CLI section, output layout; `requirements.txt` (new: `python-pptx`, `pywin32`); `requirements-dev.txt` (`pytest`) | docs |
| 12 | GitHub Actions: pytest on `windows-latest` and `ubuntu-latest` (COM tests skipped without PowerPoint → reported as skipped) | `.github/workflows/tests.yml` |

File names inside a deck folder stay as today: `NNN_<title>.png`,
`Alle_Folientexte.txt`, `Alle_Notizen.txt`.

JSON-lines events (contract 1):

```text
{"event":"start","tool":"pptx-export","version":"1.0.0","contract":1,"total":N}
{"event":"item","path":"…\\deck.pptx","status":"ok|skipped|error","out":"…","msg":"…"}
{"event":"progress","done":k,"total":N}
{"event":"end","ok":a,"skipped":b,"errors":c,"pruned":d}
```

Exit codes: 0 no errors · 2 at least one deck failed · 1 invalid arguments /
output not writable.

## 2. Acceptance criteria

| AC | Criterion |
|---|---|
| AC-P1 | CLI and GUI produce the same files for the same input. |
| AC-P2 | Second run on unchanged input: all decks `skipped`, no file modified. |
| AC-P3 | Changed deck: folder replaced, no leftover PNGs from the previous version. |
| AC-P4 | Two decks `a/x.pptx`, `b/x.pptx` → two folders. |
| AC-P5 | `--jsonl` lines validate against the contract schema; exit codes as above. |
| AC-P6 | `.ppt` deck produces texts and PNGs (Windows + PowerPoint). |

## 3. Test concept

| Type | Test | Needs PowerPoint |
|---|---|---|
| Unit | `safe_filename`, output path derivation, manifest match/mismatch, prune selection (only manifest folders), event formatting, exit-code mapping | no |
| Unit | text/title/notes extraction on a 3-slide `.pptx` created in the fixture with python-pptx (incl. a slide without notes → no notes file) | no |
| Integration | `export_tree(png=False)` twice → second run skipped; modify deck → replaced; delete deck + `--prune` → folder removed | no |
| Contract | run CLI as subprocess with `--jsonl`, validate every line against a JSON schema | no |
| E2E | full export incl. PNG of the fixture deck and of a `.ppt` saved by PowerPoint in the fixture | yes (marked `@pytest.mark.powerpoint`, skipped otherwise) |
| Negative | corrupt file (random bytes `.pptx`) → `item error`, exit 2; unwritable output → exit 1 | no |
| Regression | GUI smoke test: import `exporter.py`, call its start handler with a fake log | no (tkinter display needed → skipped in headless CI) |

Not run tests are reported as *skipped*, never as passed.

## 4. Risks and documentation

* PNG export in a child process changes how COM is initialised; covered by the E2E test on a machine with PowerPoint (manual run before review if CI has none).
* Users relying on timestamped folders use `--legacy-names` (decision Q3: none known).
* Manuals: README gains CLI usage; administrator/user manual structure (`doxs/manuals/`) is created in this PR with installation, CLI and GUI usage.
