# 8. Cross-cutting Concepts

* **File names:** `safe_filename()` removes control and Windows-forbidden
  characters, avoids reserved names, limits length.
* **Error handling:** per deck; exceptions are logged and the batch continues.
* **COM lifecycle:** `CoInitialize`/`CoUninitialize` per deck; presentation
  closed and PowerPoint quit in `finally`.
* **Target – sub-task contract:** findethedox ADR-002 (JSON-lines events,
  exit codes 0/2/1). **Target – output layout:** findethedox ADR-003.
