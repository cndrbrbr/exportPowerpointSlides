# 3. Context and Scope

```mermaid
flowchart LR
    U((User)) --> EPS["exportPowerpointSlides<br/>(GUI)"]
    SRC[("Folder tree<br/>.pptx .pptm .ppt")] --> EPS
    EPS -- "python-pptx: text, notes, titles" --> SRC
    EPS -- "COM: Presentation.Export PNG" --> PP["Microsoft PowerPoint"]
    EPS --> OUT[("Output folder<br/>&lt;timestamp&gt;_&lt;deck&gt;/<br/>NNN_title.png<br/>Alle_Folientexte.txt<br/>Alle_Notizen.txt")]
    OUT --> AMD["allmydox<br/>(indexes the .txt files)"]
    ORCH["findethedox orchestrator<br/>(target, I2)"] -. "CLI, JSON lines (target)" .-> EPS
```

Downstream contract (as-is, implicit): allmydox indexes the two `.txt` files
as plain text (whole file = page 1; slides separated by blank lines).
