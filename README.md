# GCV Loader (excel-loader)

The small add-in Excel opens for every user of the GCV tools. It opens every GCV add-in in
`%LOCALAPPDATA%\GCV\ExcelTools\addins`, applies updates waiting in `pending\` (keeping the previous version in
`previous\`), and puts the previous version back when an add-in does not start.

The GCV desktop app installs and updates the loader and the add-ins from their GitHub releases (app decision D-91).
This repository also holds the shared **release tools** (`release-tools/`): the CI checks of every `excel-*`
repository and the script that checks and publishes a release. Copies of them live in each repository's
`.github/scripts`; CI here checks that the copies match.

## Build

1. Copy `GCV Loader - shell.xlam` to `GCV Loader.xlam`.
2. Open it, Alt+F11, import `src/GcvAddin.bas`, `src/GcvLoader.bas` and `src/LoaderEvents.cls` (and
   `src/TestGcvLoader.bas` for a development build only), and paste `ThisWorkbook.code` into ThisWorkbook.
3. Save (Ctrl+S in the VBA editor): saving records the identity the release check reads.

## Release

1. Build without `TestGcvLoader` and upload it as a draft:
   `gh release create loader-v2.1.1 "GCV Loader.xlam" --draft --repo Gaza-children-village/excel-loader`
2. Push the tag `loader-v2.1.1` on `main`. CI checks the file against the tag and CHANGELOG.md, adds
   `manifest.json` and publishes. On any problem the release stays a draft.
