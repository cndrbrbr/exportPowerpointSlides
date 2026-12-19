# 2. Constraints

| ID | Constraint |
|---|---|
| C1 | Windows only: PNG export uses Microsoft PowerPoint through COM (`pywin32`). |
| C2 | Python 3.10+ (README); dependencies `python-pptx`, `pywin32`. |
| C3 | python-pptx reads only the Open XML formats (`.pptx`, `.pptm`); legacy `.ppt` cannot be opened by it (see 11, T-P3). |
| C4 | PowerPoint must not show modal dialogs (repair prompts) – stated in the README. |
| C5 | Development rules: `AGENTS.md`. |
