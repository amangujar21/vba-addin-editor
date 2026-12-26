---
name: release
description: Release a new version of the VBA Add-in Editor - tests, code review, version bump, push, GitHub release and a new local exe. Use only when the user asks to release, or to push and release. A request to push alone is not a release.
argument-hint: "[version]"
---

# Release

The user's request to release covers pushing this branch, `main` and the new tag. It does not cover force-pushing, moving a tag that is already pushed, or deleting a release: ask for those.

1. **State.** `git status` and `git fetch`. Commit finished work. Stop and ask if there are changes you can't account for, or if `origin/main` has commits this branch lacks.
2. **Check.** Run the full suite: `python -m pytest tests -n auto -m "not live" --timeout=90`, and `python -m ruff check .`. Use the verify skill for what changed since the last tag.
3. **Review.** Run the code-review skill on the changes since the last tag, once. Fix real bugs with a regression test, and run the suite again if anything changed. Tell the user about findings you leave.
4. **Version.** Use the version the user gave; else raise the middle number for features, the last one for fixes only. Set it in `pyproject.toml`, `src/vba_addin_editor/version.py` and `packaging/VBAAddinEditor.spec`. Write `.github/release-notes/vX.Y.Z.md` in plain words like the last one, and say there which live tests were not run. Add the live-test result to "Live-gate history" in `docs/architecture.md`. Commit as `Release X.Y.Z: <what changed>`.
5. **Push the code, not the tag.** Push the branch, then `git push origin HEAD:main` (a fast-forward).
6. **Wait for the Tests workflow** on that commit: find it with `gh run list --workflow tests.yml --commit <full sha>`, then `gh run watch <id> --exit-status`. If it fails, fix it and push again. The tag doesn't exist yet, so nothing has to be moved.
7. **Tag.** `git tag vX.Y.Z` and `git push origin vX.Y.Z`. This starts the Release workflow. Watch it, then confirm with `gh release view vX.Y.Z` that the zip is attached.
8. **Local exe.** In PowerShell, set `$env:TEMP` and `$env:TMP` to the full path of `build\tmp` (create it) and run `scripts/build.ps1 -Onefile`: exes under `Desktop\Coding` can't unpack into the normal temp folder. Check that `dist/build-identity.json` shows the new version. If the exe is in use, ask the user to close it.

Finish with the release link, what changed, and anything skipped or left open.
