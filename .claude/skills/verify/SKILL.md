---
name: verify
description: Prove a change to the VBA Add-in Editor works on real Excel, PowerPoint and Word files, not only in unit tests. Use when the user asks to test or verify a change on xlam, ppam or the other file types, or in live Office, and before a release that changes behaviour.
---

# Verify a change

Report what was run and what it printed. A skipped test is not a pass: name it.

## 1. Without Office (always)

Run the test files for the changed code, then try the program on Office-made files:

```bash
export PYTHONPATH=src
python -m vba_addin_editor --self-test tests/fixtures/xlam/RealAddin.xlam
python -m vba_addin_editor --self-roundtrip tests/fixtures/xlam/RealAddin.xlam
python -m vba_addin_editor --self-roundtrip tests/fixtures/ppam/RealAddin.ppam
```

Use the other types (`xlsm`, `pptm`, `docm`, `dotm` under `tests/fixtures/`) when the change can reach them. If the fixtures are missing, `python scripts/make_office_fixtures.py` makes them; it starts Office, so step 2's rules apply.

Also try one thing that should be refused or fail, and check that it does so cleanly. For a change to the window, take a screenshot and look at it.

## 2. In live Office (when code that talks to Office changed, or the user asks)

1. Ask first unless the user already asked for live tests: they take over the screen for minutes. Open Excel, PowerPoint or Word windows block saves, so ask the user to close them. Never close them yourself.
2. Run only the live tests that cover the change, one file at a time:

   ```bash
   VBAAE_LIVE_OFFICE=1 PYTHONPATH=src python -m pytest tests/integration/test_live_paste.py -m live -v --timeout=300
   ```

   | Changed | Test file in `tests/integration/` |
   |---|---|
   | Save while loaded, in-place update | `test_live_reload_office.py` |
   | Export between add-ins | `test_live_copy_office.py`, `test_live_export_edges.py` |
   | UserForms | `test_live_userforms.py` |
   | Ribbon view, dragging, icons | `test_live_ribbon_view.py` (moves the real mouse) |
   | Paste Macro | `test_live_paste.py` |
   | Word, `.xlsm`, `.docm`, `.dotm` | `test_live_file_types.py` |

3. Stop only Office processes the test started, by process id. Never by name: that closes the user's workbooks without saving.
4. If Word fails oddly, stop and read the event log before running anything again (see CLAUDE.md on Office Tab).

## 3. Speed

If the change touches opening, saving or redrawing, time a save before and after it. Saving to a loaded add-in must stay as fast as it was.
