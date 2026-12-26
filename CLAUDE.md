# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

Windows-only, offline Tkinter/ttk app that edits VBA source (and existing OOXML parts) inside Excel `.xlam`/`.xlsm`, PowerPoint `.ppam`/`.pptm` and Word `.dotm`/`.docm` files (`domain/file_types.py` is the one table) **in place**: verified candidate → atomic commit, keeping the old file as a same-folder backup unless the user turned automatic backup off. No Office automation, with two exceptions: live reload (`platform/office_live.py`), which on Save closes an add-in Office has loaded and loads it again, and reading Office's icons (`platform/office_icons.py`) in a hidden Excel of the editor's own. VBA parsing/writing goes through `pyopenvba==6.6.0` (exact pin; the adapter imports its internals).

## Commands

```powershell
pip install -e .[dev]                      # re-run after adding new modules under src/
python -m pytest tests/unit/test_ribbon_service.py -x   # while working: only the files you touch
python -m pytest tests -k "class_delete" -q
python -m pytest tests -n auto -m "not live" --timeout=90   # before commit: full suite in parallel (~1.5 min)
python -m pytest tests -q                  # full suite serially (~3.5 min; live tests skip without fixtures)
python -m pytest tests -m live -v          # live Office gate; needs tests/fixtures/* (gitignored)
python scripts/make_office_fixtures.py     # Excel/PowerPoint author those fixtures (Office installed)
$env:VBAAE_LIVE_OFFICE=1; python -m pytest tests -m live   # also load each saved file in real Office
python -m ruff check .
python -m pyright src                      # baseline has 22 errors, all read (None checks and dynamic attributes); look at every new one: an ignored one was a dead Save button
python -m vba_addin_editor                 # run the GUI
python -m vba_addin_editor --self-test path\to\file.xlam
python -m vba_addin_editor --self-roundtrip path\to\file.ppam
scripts/build.ps1 -Onefile                 # dist\VBAAddinEditor.exe (dev build)
scripts/build.ps1 -Release                 # strict gate: clean tree, tests, lint, pyright, real fixtures
```

- The installed `vba_addin_editor` may be an editable install of another checkout: run tests here with `PYTHONPATH=src` (or reinstall).
- Build smoke tests need `tests/fixtures/xlam/Demo.xlam`; `-Release` also needs `RealAddin.xlam`, `RealAddin.ppam`, `RealPresentation.pptm`. `tests/fixtures/` is gitignored. A synthetic Demo can be made with `conftest.build_xlam`. Never copy the user's own add-ins into the repo.
- Releases: onefile exe + `.sha256` zipped as `VBAAddinEditor-vX.Y.Z-Windows.zip` on GitHub. Version lives in three places: `pyproject.toml`, `src/vba_addin_editor/version.py`, `packaging/VBAAddinEditor.spec`.
- Some shells can't launch `dist\...exe` directly; use PowerShell `& ".\dist\VBAAddinEditor.exe"` or `cmd /c`.

## Architecture

Layers under `src/vba_addin_editor/`: `domain` (state), `adapters` (bytes), `services` (operations), `platform` (Windows and Office), `ui` (Tk). Read the part of `docs/architecture.md` for a layer before working in it. What the code alone doesn't make plain:

- `DocumentSnapshot` is the trusted state as opened, `DocumentDraft` the editable one. Only snapshot capabilities authorize delete/rename.
- Bytes are touched only in `adapters/`: `pyopenvba_adapter.py` is the single VBA seam, `ooxml_package_adapter.py` the only code that reads/rewrites ZIP entries. The user's Office is reached only through `platform/office_live.py` (Word's side: `office_word.py`).
- `domain/file_types.py` is the one table of file types: ask it, don't test extensions.
- Worksheets are copied lexically (`sheet_copy.py`, `sheet_parts.py`), without an XML library, so what isn't understood survives.
- Paste Macro (`paste_service.py`) is the user's main way in: their macros are written by an LLM and come through Notion.
- `main_window.py` owns the window. Files open as tabs, and `_TabField` descriptors make `self.draft` etc. mean the active tab.
- Colours come only from `theme.py`: use a named style (the one for the ground it sits on: frame, `Editor…` sheet, `Raised…`) or `theme.palette()`, not a hex colour. Make dialogs with `theme.dialog`/`theme.present`, large containers with `widgets.Ground`, list icons with `widgets.list_icon`.
- Pack bars (status bar, banners, button rows) before the expanding widget, or a small window pushes them off-screen.
- The process is DPI aware (`theme.enable_dpi_awareness()` before `tk.Tk()`): fonts are in points and scale by themselves, but every size in pixels is written for 96 DPI and goes through `theme.px(...)` / `theme.size(...)`. `tests/integration/test_dpi_ui.py` runs the window at 150 %.

## Invariants that are easy to break

- Never read back a file the editor wrote (candidate, committed add-in, backup, captured session copy): Defender scans a freshly written macro package on its first open **for read**, which takes seconds; stat, rename and write-only opens don't trigger it. Verify through the writing handle (`write_verified`, `write_bytes_atomic`); `FileFingerprint.written_identity` is proof of content while the path keeps that identity. Sole exception: `platform/prescan.py` deliberately opens the saved file on a daemon thread after a save; `_run_in_background` and `restore_backup` call `Prescan.settle()` first, and it holds the GC pause (`_hold_gc`) until its thread ends.
- The fast rename commit is only allowed when `rename_commit_preserves_metadata` holds; otherwise `ReplaceFileW`. Lock probes ask for write+delete access, never read.
- Automatic backup is a user setting (`Settings.auto_backup`, default on). UI text that promises a backup must check it.
- Open and save run through `MainWindow._run_in_background` with `_saving` set and cyclic GC disabled. Don't touch Tk from the worker.
- No change → no write. Office host running / file locked / fingerprint changed → save blocked, draft kept.
- Untouched package members (including malformed baseline XML) stay byte-identical; only XML in the change set is parsed/validated. Don't reintroduce parse-all verification.
- The ZIP entry set changes only by `draft.added_member_paths()`, `draft.removed_member_paths()` and an approved signature drop. Removals are only images no ribbon control shows, added by `icon_service` (icon replaced / `remove_unused_images`) and nothing else. Undo of package additions/removals goes through the `"package"` snapshot in `_batch_edit`.
- All files open and stay editable (adapter always passes `allow_protected`). XML-only saves keep `vbaProject.bin` byte-identical. OPC signatures block XML edits.
- **Live Office.** Read `docs/live-office.md` before changing or testing anything that talks to a running Office: `platform/office_live.py`, `office_word.py`, `office_icons.py`, `services/live_*.py`, `LivePrimer`, or a live test. It lists what crashes Office, hangs it or loses the user's work, and structure tests can't show any of it. In short: no `GetObject(path)`, every COM call through `_retry`, `_primer.settle()` before reading the add-in's file, and a full reload whenever an in-place update isn't certain to work.
- Exporting again must update, never duplicate: an unchanged second export changes nothing at all (`_nothing_changed` in `test_export_updates.py`), and code only the target has stays. The marker comments (`export_links.marker`) are how copies are found: don't reword them. `<x14:definedName>` in a workbook's extensions is not a defined name (`_is_defined_name`); taking it for one made a file Excel refuses.
- Ribbon images must use `rs.IMAGE_REL_TYPE` (`…/officeDocument/2006/relationships/image`); the legacy `…/office/2006/relationships/images` is silently ignored by Office and is repaired on open. Structure tests can't catch this: check icon changes in real Excel.
- Ribbon clicks: a single click selects, a double click opens the macro. The pick happens when the button comes up, because a press may become a drag; the rest of a drag is bound to the window, not the widget it began on.
- Document modules (`ThisWorkbook`, sheets, copied sheet modules) are never deletable/renamable. Verified UserForms are delete-only; other designers stay locked.
- UserForm layouts are written only by copying a finished `FormStorage` (new forms before `add_module`, so they're declared `BaseClass`; edited ones set `host._pending_mutation`). Never call `host.forms()` on a host that will `save()` (pyOpenVBA writes back any form it read); edit on a scratch CFB via `edit_form_storage`.
- An edited layout must drop `TypeInfoVer` from its `\x03VBFrame` header, or Excel refuses the form. This only shows when Office loads without recompiling, which is why `scripts/office_check.py` runs a report module saved in the file.
- In `MainWindow`, editor widgets hold unflushed text: call `_flush_all_editors()` before reading/mutating the draft. After mutating the draft programmatically, reload editors **before** checkpointing (see `_batch_edit`). `on_module_selected`/`on_xml_part_selected` ignore re-selection; navigate with `_open_module_at` / `_open_xml_at`.

## Tests

- `tests/conftest.py` builds synthetic packages (`build_xlam`, `build_xlam_with_class`, `build_pptm`, `build_xlam_with_ribbon`, `build_port_source`); `tests/sheet_builders.py` builds Excel add-ins with worksheets. Not a substitute for the live-Office gate.
- GUI tests use a real withdrawn `tk.Tk()`, set `VBAAE_SESSION_ROOT` to a temp dir, and monkeypatch `messagebox` / `ribbon_dialogs.choose` / `main_window.ask_review` (an unpatched review dialog fails instead of hanging). Never call `tk_popup()` (use `prepare_menu()` / `prepare_context_menu()`); for the outline's `+`, patch `MainWindow._prompt_name`. Key events don't reach the withdrawn window.
- Ribbon view tests drive the designer like a user: `window._show_view(1)`, `select_start(element.start)`, set a field's `var`, call `commit()`, assert on `draft.xml_part_by_path(...).text` and undo.
- Running tests: while working, run only the test files for what you changed (`-x` stops at the first failure); run the full suite with `-n auto` (pytest-xdist) before committing or releasing. Don't delete tests to make the suite faster: its time is spread evenly (no test over ~2.5 s) and about half is per-test setup (a fresh Tk window and `MainWindow`). Keep each test independent so `-n auto` stays safe: no shared files or global state between tests, and don't share a window across tests.
- Isolation `conftest.py` provides for every test: no reading of Office's icons (give `IconStore` a `reader`); its own `VBAAE_SESSION_ROOT` (sessions + settings) under `tmp_path`; Office processes reported as not running (`windows_processes.running_process_names` stubbed, except for `live` tests), so Excel or PowerPoint open on the desktop doesn't block test saves (tests that want "Office running" set `save_service.process_probe`); and `tk.Tk()` retried when Tcl briefly can't read `init.tcl`/`auto.tcl` under parallel start-up (otherwise GUI fixtures turn that into a silent "no display" skip). A new skip or an `office_running` block in a test run means isolation broke. `_no_hidden_errors` fails any test in which a Tk callback raised (the packaged program has no console; there `MainWindow._on_callback_error` shows and logs it). Code switched off under `PYTEST_CURRENT_TEST` is code no test sees: keep such switches out of new code; the save's head start runs up to its thread in every GUI test, and wholly with `@pytest.mark.real_stager`.
- `pyopenvba` upgrades: re-read its `_host.py` save path and `vba.py` mutation methods first; `pyopenvba_adapter.py` is the only upgrade seam.

## Working agreement (the user's own choices)

- Testing: while working, only the tests for what changed; the full suite once at the end. Live Office tests only when code that talks to Office changed; they take over the screen, so ask first. No repeat runs of passing tests, no extra benchmarks unless asked. A Stop hook (`.claude/hooks/stop_check.py`) runs lint and the unit tests by itself when code changed, but not again after a full run that passed on the same code.
- Long jobs: before starting, say in a sentence or two what you plan and roughly how long it will take. Then give a short update at each new part of the work, on a change of plan, and before anything slow or anything that opens Office windows. The user has had to ask what was going on after 10 silent minutes.
- When a job runs well past that estimate, or the same live test fails twice, stop and say what is known, what is in the way and what the choices are.
- Do what was asked. List other worthwhile work at the end instead of doing it.
- For a visible change to the window, look at screenshots, then have one fresh subagent criticise them against the request (this is the user's standing request for that subagent). Fix what holds up; two rounds at most. Skip it for small fixes.
- When a piece of work is done and its tests pass: commit to the working branch and, if the program changed, build a new `.exe` without asking. Push or release only when the user asks. The `verify` skill says how to try a change on real files, the `release` skill how to release.
- The user wants the whole goal met, not a subset with a list of exceptions: look for a way round a limit before reporting it as one. Ask early about what would change the design (file sizes, Quick Access Toolbar pins, what is open first), not after building it.
- End an Office process only by the process id of one you started, also from inside a script. Ending Excel, PowerPoint or Word by name closes the user's own files without saving.
- Never change the user's own Office settings (`Excel.officeUI`, registry) without asking; a test that needs to backs up and restores the file.

## Project state

- `README.md` holds user-facing behavior, the safety model and the release gate. Which version passed the live gate is in "Live-gate history" in `docs/architecture.md`. Code comments cite "plan N.N" sections from plans removed from the tree (in git history).
- `-Release` still fails on pre-existing pyright errors (22), so releases are `-Onefile` dev builds from the GitHub workflow.
- In-place saves took 0.86 s in 0.22.0 (0.84 s in 0.21.0): measure before and after adding work to a redraw or a save.
- A module's code may start with a blank line or a pasted `Attribute VB_Name` line: `_set_body`/`_new_module_source` then put a blank line after the header (`needs_separator`). `host.set_module` alone takes such code for a whole source and drops the module's own header.
