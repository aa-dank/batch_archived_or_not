# AGENTS.md

This file provides guidance to WARP (warp.dev) when working with code in this repository.

## Development

- The desktop client is intended only for Windows employee workstations; this platform scope does not apply to the separate Archives App server.
- The project requires Python 3.13 or newer (`.python-version` selects 3.13); the README's Python 3.8 requirement is outdated. Use `uv.lock` for the resolved dependencies. The Archives App SDK is pinned to a Git commit in `pyproject.toml` and `requirements.txt`.
- Install the locked environment and run the desktop app from the repository root:

  ```powershell
  uv sync --locked
  uv run --locked python batch_archived_or_not.py
  ```

- Running or importing the app requires the ignored local `creds.py` to define `APP_API_USERNAME` and `APP_API_PASSWORD`; see the README for its format. The default `ADDRESS` in the script points to the production Archives App. Submitting a directory uploads its files to that server; launching the GUI alone does not.
- An offline syntax check that does not import credentials or contact the API:

  ```powershell
  uv run --locked --no-sync python -B -c "from pathlib import Path; compile(Path('batch_archived_or_not.py').read_bytes(), 'batch_archived_or_not.py', 'exec'); print('Syntax check passed')"
  ```

- There is currently no checked-in test suite, test runner, lint configuration, or build recipe. If a pytest suite is added, `uv run --with pytest pytest` runs it and `uv run --with pytest pytest path/to/test_file.py::test_name` runs one test; the latter path and name are placeholders. Tests importing the app can substitute a `creds` module before import and mock the SDK to avoid the production API.
- PyInstaller is a dependency, but no executable-build command or spec is maintained here. A packaged app must account for `pyproject.toml`, which is read beside the script at import time, and `app_icon_.ico`; the imported local `creds.py` may also be bundled.

## Architecture and behavior

- `batch_archived_or_not.py` contains the entire desktop client. It loads the version from `pyproject.toml` at import time; `main()` starts the PySide6 `GuiHandler`. The GUI gathers options and starts a `HeavyLifter` `QThread`; its signals carry progress, HTML status messages, and errors back to the UI. Cancellation is checked between files, not during an in-flight request, and returns without exporting partial results.
- The worker counts eligible files and then traverses the directory again, respecting the recursive option and ignoring `.DS_Store`, `Thumbs.db`, and `~$` temporary files. It reuses an `httpx.Client` and calls the pinned `ArchivesApp.file_locations()` for each file, with size-dependent upload timeouts. TLS verification is currently disabled.
- The SDK posts the file contents to `/api/archived_or_not` on the Archives App. The server hashes the uploaded content and looks up the canonical file and its indexed locations, so matching is by content, not filename; the client does not query the database directly. A 200 response is a list of Records-root-relative paths, 404 means the server found no file or no locations, and other statuses are errors. Returned paths are converted to `N:\PPDO\Records\...`; source exclusion standardizes path separators and compares strings exactly, without resolving mapped-drive/UNC aliases or other equivalent paths.
- Results map source paths to location lists, the string `"None"` for 404, or error/skip strings. “Only missing files” changes GUI display, not the exported result set. Source exclusion filters the location list before both display and export. `json_export` writes the mapping; `excel_export` uses pandas/openpyxl to create one row per location or a missing/error row. An empty location list produces no Excel row.
- Files over `MAX_FILE_SIZE_MB` (1000 MiB) are recorded as skipped when the size check succeeds.

## Related system context

- The server-side endpoint and path construction are in `../archives_app/archives_application/archiver/routes.py` (`archived_or_not_api` and `cleanse_locations_dataframe`).
- When available, `N:\PPDO\BS\Records Department\Archive_Data\reference\ARCHIVES_DB_AND_FILE_SERVER_REFERENCE.md` describes the archives database and file-server path conventions. Database location directories are relative to the Records root and use forward slashes.
