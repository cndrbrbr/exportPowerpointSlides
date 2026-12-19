# 10. Quality Requirements

| ID | Scenario | Expected (target) |
|---|---|---|
| Q-P1 | One deck is corrupt among 200. | Logged as `item error`; exit code 2; all others exported. |
| Q-P2 | Same tree exported twice without changes. | Second run: all decks `skipped`, no file written. |
| Q-P3 | A deck is changed. | Its folder is replaced completely; no stale PNGs remain. |
| Q-P4 | PowerPoint hangs on a dialog. | Deck aborted after the timeout, PowerPoint process ended, batch continues. |
| Q-P5 | The GUI is used as before. | Same output as the CLI with the same options. |
