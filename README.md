# Share Space Saver

A portable Windows tool for file shares:

- **Finds duplicate** PDFs, pictures, Word and Excel files, rates how sure it is about each match, and moves the extra copies to a quarantine folder you can undo from.
- **Shrinks** PDFs and pictures without changing their content, metadata or dates.

**Download:** the latest `ShareSpaceSaver.exe` (window) and `ShareSpaceSaverCLI.exe` (command line, for scheduled tasks) are on the [Releases page](../../releases/latest). Nothing needs installing. Copies of the app check for a newer release when they start and offer to update themselves.

**Documentation:** [dist/README.md](dist/README.md). The same file ships with each release.

## Building and releasing
1. Set up Python 3.14 and the build environment once (see `requirements.txt`).
2. Raise `VERSION` in `share_space_saver/version.py` and commit.
3. Run `.\release.ps1 -Notes "What changed"`. It builds both exes, tags `v<VERSION>` and publishes the GitHub Release.
