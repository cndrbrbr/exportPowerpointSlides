# 5. Building Block View

## 5.1 As-is

| File | Content |
|---|---|
| `exporter` (canonical, no extension, CRLF) | `safe_filename`, `find_powerpoints`, title detection (`get_slide_title`, `find_biggest_text_in_upper_third`), `extract_slide_text`, `extract_slide_notes`, `export_slides_with_powerpoint` (COM), `process_powerpoint`, tkinter `GUI` |
| `exporterpy3.13.5.py` | older copy with simpler title and filename logic (to be removed, decision Q4) |

## 5.2 Target (I1)

```mermaid
flowchart TB
    gui["exporter.py<br/>tkinter GUI (thin)"] --> core
    cli["pptx_export.py main()<br/>argparse, --jsonl"] --> core
    core["pptx_export.py core<br/>find_decks · plan (manifest) ·<br/>extract_texts · export_pngs ·<br/>write_atomic"]
    core --> com["PowerPoint COM"]
    core --> pptx["python-pptx"]
```

| Module | Responsibility |
|---|---|
| `pptx_export.py` | GUI-free core + CLI; contains all functions of today's `exporter` except the GUI |
| `exporter.py` | renamed `exporter`; GUI only, calls `pptx_export.export_tree()` with a log callback |
| `tests/` | pytest suite (new) |
