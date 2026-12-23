# Change Log

## 0.3.10 — 2026-12-23

- Fixed rendered side-by-side comparisons of password-protected Office files
  in Source Control and Git Graph. Once both preview sessions have decrypted
  their side, the diff is computed from the decrypted bytes, so content and
  formatting differences are marked just like for unprotected files. Each
  preview may prompt for the password separately.
- Added password-protected style fixtures and extension-host coverage for the
  encrypted formatting-diff flow.

## 0.3.9 — 2026-12-23

- Added formatting-aware comparison for Word and Excel. Pure formatting
  changes now mark the affected blocks or cells and count toward the diff
  total.
- Word comparison now includes font name, font size, bold/italic/underline/
  strike, font colour, highlight/shading, paragraph shading, table/cell
  shading, and table style font/colour/shading definitions. Word markers are
  block-level, as before.
- Excel comparison now includes font name, font size, bold/italic/underline/
  strike, font colour, and fill colour. Blank cells with direct cell styles
  inside the visible range are compared too.
- Formatting comparison is used by rendered Git comparisons, multi-version
  comparisons, and encrypted versions after decryption. The preview still
  does not render these additional font/fill styles; only diff markers and
  counts change.
- Added style fixtures and parser/UI checks covering formatting-only changes.

## 0.3.8 — 2026-12-23

- Added black/white preview themes with a toolbar toggle button in Word and
  Excel. The preference is shared by all Office previews, remembered in
  globalState, and starts by following the active VS Code color theme. Word
  pages stay white; the preview chrome, background and Excel grid switch
  palettes.
- Added Excel table zoom controls (50%–200%). Row virtualization, first
  difference reveal and scroll synchronization now account for the zoom.

## 0.3.7 — 2026-12-23

- Commit version tabs and the VS Code window title now include the commit
  subject alongside the short hash, for example
  `report (a1b2c3d · third commit).xlsx`. Working tree and index tabs keep
  their localized labels.
- The compact version badge inside the preview remains the short hash; the
  full commit date/author/subject is still available as its tooltip.

## 0.3.6 — 2026-12-23

- When the working tree matches HEAD, the multi-version picker now
  preselects the two newest commits instead of the working tree and the
  newest commit (which are identical in a clean repository). If the file has
  local changes, it still preselects the working tree and newest commit.
- Multi-version comparisons now scroll one compared pane to the first
  difference after it is computed; the shared scroll sync brings the other
  version panes along. This makes differences on large or wide sheets visible
  even when they are outside the initial viewport.

## 0.3.5 — 2026-12-23

- Encrypted versions in multi-version comparisons now participate in
  difference detection after they are decrypted. The coordinator uses the
  plain bytes produced by each preview session (including the shared-password
  flow), so Word blocks, Excel cells, and Excel row/column markers are
  highlighted for encrypted documents too.
- The base version remains unmarked; all other encrypted versions show
  “N change(s) vs base” and their version-colored diff markers after the
  password prompt succeeds.

## 0.3.4 — 2026-12-23

- Multi-version comparisons now assign each selected version a distinct
  accent color based on its position (neutral base, then blue, violet,
  magenta, and teal). The accent is used for the version and diff badges,
  Word block outlines, Excel cell and row/column header markers, and the
  changed-sheet dot.
- Change-kind colors are preserved: additions remain green, removals red, and
  modifications yellow, so version identity and change type are visible at
  the same time.

## 0.3.3 — 2026-12-23

- Multi-version comparisons of encrypted files now ask for the password once
  for the whole version set. Other versions reuse the entered password,
  including versions that are still loading concurrently or restored tabs.
- The shared password is only kept in memory while at least one version tab
  from that set remains open; closing the last one clears it. Versions with a
  different password still prompt again.
- The password prompt now shows the original file name instead of a synthetic
  version tab name.

## 0.3.2 — 2026-12-23

- Multi-version comparison can also be started from the editor tab context
  menu and from Office files in the Source Control view, in addition to the
  Explorer context menu, preview title actions, and the Command Palette.
- The multi-version command now resolves its target from Source Control
  resource-state arguments (single object, arrays, or spread arguments) as
  well as editor/tab resource URIs.
- Renamed the Chinese command label to “多版本对比...” to match the feature
  name used in this workflow.

## 0.3.1 — 2026-12-23

- Excel comparison views now highlight the row number and column letter for
  every row or column that contains changed, added, or removed cells. The
  header uses the matching diff color; a row or column containing mixed kinds
  is shown in the changed color.
- Header markers work in Git comparisons and in multi-version comparisons,
  and remain when scrolling, switching sheets, or updating the diff.

## 0.3.0 — 2026-12-23

- **Compare Multiple Versions...** for Office files in Git. The picker lists
  the working tree, the index, and recent commits (from all branches) that
  changed the file; 2–5 selected versions open side by side in separate editor
  groups.
- Each version opens in a version-labelled tab with a toolbar badge and
  tooltip. The version URIs are restored by VS Code after a window reload.
- The oldest selected version is the base. Other versions highlight changed
  Word blocks / Excel cells relative to the base and show “N change(s) vs
  base” in the toolbar.
- Version tabs share the rendered comparison's synchronized scrolling and
  Excel sheet switching, and reconnect to the same set after reload.

## 0.2.1 — 2026-12-23

- Synchronized scrolling in rendered comparisons: scrolling one side moves the
  other side too. Word uses proportional document scrolling; Excel mirrors the
  current worksheet's grid position.
- In Excel comparisons, selecting a worksheet on one side switches the other
  side to the worksheet with the same name when it exists.
- Comparison scroll positions continue to sync when a side is still loading;
  the latest position is applied once its content is ready.

## 0.2.0 — 2026-12-23

- Git comparisons for Word and Excel:
  - Changed files opened from Source Control or "Select for Compare" use VS
    Code's rendered side-by-side diff. Word blocks and Excel cells are marked,
    and Excel sheet tabs with changes get a dot.
  - Added **Office Viewer: Compare with Git HEAD**, which opens a rendered
    comparison for tracked files and falls back to a semantic text diff for
    encrypted or new files.
  - Both sides show an Original / Modified badge with the number of changes.
    "Open with Default App" is hidden for read-only Git revisions.
  - Git revisions are read as raw binary blobs (bypassing Git textconv), and
    Git LFS objects already cached on the machine are resolved.

## 0.1.0 — 2026-12-23

- Initial release.
- Read-only custom editors for Word (`.docx`, `.doc`) and Excel
  (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`).
- Word: semantic HTML rendering with images and tables, outline navigation,
  zoom and fit-to-width.
- Excel: lazy worksheet loading, virtualized row rendering, merged cells,
  column widths, formatted values, formula bar, cell copy and hyperlinks.
- Password-protected Word and Excel files can be opened by entering the
  password; decryption happens locally in memory and is never persisted.
- Local-only parsing, sanitized Word HTML, strict CSP, localized Chinese and
  English UI.
