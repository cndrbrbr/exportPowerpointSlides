# 6. Runtime View

## 6.1 As-is – one deck

1. Create `<target>/<YYYYMMDDHHMMSS>_<deck>/`.
2. python-pptx opens the deck; per slide: title, text, notes.
3. Write `Alle_Folientexte.txt` and `Alle_Notizen.txt` (the notes file is
   written even when empty).
4. Start PowerPoint (COM), open read-only, export all slides as PNG into
   `_ppt_png_export/`, close, quit.
5. Rename PNGs to `NNN_<title>.png`, delete temp folder.

## 6.2 Target (I1) – one deck

```mermaid
sequenceDiagram
    participant C as CLI / GUI
    participant K as core
    participant M as manifest.json
    participant P as PowerPoint
    C->>K: export_tree(src, out, options)
    K->>K: target = out / rel(deck parent) / stem
    K->>M: read (if present)
    alt manifest matches mtime+size+tool version
        K-->>C: item skipped
    else new or changed
        K->>K: work in target + ".tmp"
        K->>K: texts (python-pptx; .ppt → via PowerPoint COM text)
        K->>P: Export PNG (timeout per deck)
        K->>M: write manifest into tmp
        K->>K: replace target with tmp
        K-->>C: item ok / error
    end
    K-->>C: end (ok, skipped, errors)
```
