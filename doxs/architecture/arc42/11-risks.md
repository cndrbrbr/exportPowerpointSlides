# 11. Risks and Technical Debt

| ID | Finding (verified in code) | Addressed in |
|---|---|---|
| T-P1 | Output folder `<timestamp>_<deck>` per run → duplicates downstream. | I1 (ADR-003) |
| T-P2 | Two diverging copies of the script. | I1 (remove `exporterpy3.13.5.py`) |
| T-P3 | `.ppt` is listed as supported, but `Presentation()` of python-pptx runs first and cannot open `.ppt`, so the whole deck fails (expected from the library; not yet tested on a real `.ppt`). | I1: read texts of `.ppt` through PowerPoint COM |
| T-P4 | `Alle_Notizen.txt` is written even when there are no notes (README says "only if present"). | I1: write only when notes exist |
| T-P5 | No timeout for COM; a modal dialog blocks forever. | I1: per-deck timeout |
| T-P6 | Two decks with the same name in different folders get different timestamped folders today; with stable names they would collide unless the relative path is part of the folder. | I1: folder includes the relative path |
| T-P7 | No automated tests. | I1: pytest + CI |
