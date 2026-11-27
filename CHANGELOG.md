# Changelog

GCV Loader: the add-in Excel opens, which opens every installed GCV add-in. Versions follow SemVer; a release is
tagged `loader-v<version>`.

## 2.1.1

- Fixes error 1004 (`OnTime`) when a workbook opens in Protected View: the add-ins load after **Enable Editing**.
- Moves to its own repository, `excel-loader`, with the shared CI and the release tools (from `excel-updater`, which
  is retired). The GCV desktop app installs and updates the loader and the add-ins from their releases.
- Records its identity when saved (`GcvAddin`), so its release is checked like every add-in's; it needs no ribbon.

## 2.1.0

- Waits for the first workbook before opening the add-ins, so Excel's start screen stays.

## 2.0.0

- Applies updates waiting in `pending\`, opens the add-ins, and puts the previous version back (marked "bad") when an
  add-in does not start.
