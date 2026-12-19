# 4. Solution Strategy

* **As-is:** one script; text and slide titles via python-pptx (title = largest
  text in the upper third of the slide), images via PowerPoint COM
  (`Export(…, "PNG", 1920, 1080)`) into a temp folder, then renamed by title.
  Work runs in a background thread of a tkinter GUI.
* **Target (I1):** separate the export core from the GUI into an importable,
  GUI-free module with a command-line entry point that follows the common
  sub-task contract (findethedox ADR-002) and writes to stable folders with a
  manifest (findethedox ADR-003). The GUI becomes a thin front end of the
  same core.
