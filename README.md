# Desktop Icon Positions

Save the positions of your Windows desktop icons and put them back when something scrambles them (a game changing the resolution, a monitor being unplugged, a remote session, a driver update…).

It talks to the desktop through its own shell interfaces (`IFolderView`), so it identifies every icon by its **real path**, moves icons without touching the memory of any other program, and does not touch the registry or restart Explorer.

> 🇬🇷 Ελληνική περιγραφή: [README.el.md](README.el.md)

## Features

- **Save and restore** the position of every desktop icon. Backups are small, readable `.json` files.
- **Icons are recognised by their real path**, not by the text under them. A restore still works after you change the Windows language ("Recycle Bin" ↔ "Κάδος Ανακύκλωσης"), toggle *File name extensions*, or when two icons have the same name (e.g. one on your desktop and one on the public desktop).
- **Visual preview** of each backup: a scaled drawing of the desktop with the real icons, shortcut arrows and folder/image thumbnails. Hover an icon to see its name; the enlarged window shows the labels.
- **See what will change before you restore.** The preview compares the backup with the current desktop: green outline = new position, dashed orange = where the icon is now (with an arrow), dashed red = no longer on the desktop. A summary ("12 will move, 30 unchanged, 2 not on desktop") is also shown in the confirmation dialog, and nothing happens if everything is already in place.
- **Adjusts positions to a different resolution or scale.** If the backup was made at another resolution or display scale, each icon is put in the cell of the new grid that keeps the same distance from the nearest edge, instead of at the same pixel (can be switched off). The preview shows the adjusted result.
- **Records the resolution and the display scale** (e.g. `2560x1440 @ 125%`) of every backup; they are shown in the list and used for warnings. They are measured as real pixels even if the scale was changed without signing out.
- **Safety net:** a `Pre-restore` backup is made automatically before every restore.
- **Automatic backup at logon** (optional): runs silently without a window, waits for the desktop to load, skips the backup if nothing changed and keeps the newest 20.
- **Languages:** English and Greek are built in; any other language can be added with a plain text file (see [Translations](#translations)).
- **Dark mode:** follows the Windows app theme by default; *Auto / Dark / Light* can be chosen in the settings.
- **Portable:** everything lives next to the program (see [Files](#files)). The only thing outside the folder is the optional logon entry, which you control with a checkbox.
- Remembers the window position and size, the splitter position, the language and the theme.
- Writes an error log (`DesktopIconPositions.log`) next to the program when something goes wrong.

## Requirements

- 64-bit Windows 10 or 11
- .NET Framework 4.x (already part of Windows)
- Desktop setting **View ▸ Auto arrange icons must be off**, otherwise Windows does not allow icons to be placed freely (the program tells you if it is on)

Developed on Windows 11 (64-bit, 125% display scale). Other Windows versions and scales have not been tested.

## Build

No Visual Studio or SDK is needed. The build uses the VB compiler that ships with Windows.

1. Put these files in one folder: `DesktopIconPositions.vb`, `DesktopIconPositions.ico`, `app.manifest`, `build.bat`.
2. Run `build.bat`.
3. `DesktopIconPositions.exe` appears in the same folder.

If the build fails, the error lines are printed in the window.

**Automatic check on GitHub.** `.github/workflows/build.yml` compiles the program on a Windows machine at every push, so a compile error shows up as a red ✗ on the commit. The built `.exe` (not code-signed) is attached to the workflow run for 14 days.

## Use

| Action | What it does |
|---|---|
| **Save positions** (`Ctrl+S`) | Saves the current layout as a new backup |
| **Restore selected** (`Enter`, double-click, or right-click ▸ Restore) | Shows above the preview what will change and asks for confirmation; after the restore it offers **Undo** for 20 seconds |
| **Restore from file…** | Copies a backup file from anywhere into the `Backups` folder (as `Imported …`) and restores it the same way |
| **Enlarge preview** (or double-click the picture) | Opens a large, resizable preview; `Esc` closes it |
| **Show changes vs. current desktop** | Turns the comparison overlay on or off |
| **Search box** (`Ctrl+F`) | Filters the list by date, type, screen or file name |
| **⚙ Settings** | Language (and a translation template), theme *Auto / Dark / Light*, automatic backup at logon, adjusting positions to another resolution or scale, the backups folder, About |
| **Open folder**, **Delete selected** (`Del`) | Manage the backups |
| **Status bar** | Shows the last message; click it to see the history of messages |

The list shows when each backup was made, its type (manual, automatic, before a restore, imported), the number of icons and the screen (resolution @ display scale). The splitter between the list and the preview can be dragged; the list keeps its width when the window is resized.


## Files

Everything is created next to `DesktopIconPositions.exe`:

```
DesktopIconPositions.exe
settings.json                 language, theme, window position, splitter, options
DesktopIconPositions.log      error log (created only when something goes wrong)
Backups\
    Icons 20261219_110101.json       manual backups
    Auto 20261219_093012.json        automatic backups (newest 20 kept)
    Pre-restore 20261219_112200.json taken before each restore
    icons.cache                      icon pictures shared by all backups
lang\                         optional translations
    template.txt                     exported from the program (⚙ Settings ▸ Export translation template)
    fr.txt                           a translation you made
```

A backup looks like this:

```json
{
  "Format": 1,
  "Created": "2026-12-19T11:01:01",
  "Screen": "2560x1440",
  "Dpi": 120,
  "Work": { "X": 0, "Y": 0, "W": 2560, "H": 1390 },
  "Icons": [
    { "Name": "This PC", "Path": "::{20D04FE0-3AEA-1069-A2D8-08002B30309D}", "X": 0, "Y": 0 },
    { "Name": "report.pdf", "Path": "<Desktop>\\report.pdf", "X": 93, "Y": 0 }
  ],
  "Layout": { "CellW": 93, "CellH": 121, "IconW": 56, "IconH": 56, "IconDX": 18, "IconDY": 10, "LabelDY": 70 }
}
```

`<Desktop>` and `<PublicDesktop>` stand for the desktop folders of the current account, so a backup also matches on another account or when the desktop is moved to OneDrive. `Format` is the version of the file layout; a file with another number is not accepted.

Deleting `settings.json` resets the settings. Deleting `icons.cache` only removes the pictures; the next manual backup recreates them.

## Translations

English and Greek are built in. To add a language:

1. Open **⚙ Settings** and press **Export translation template**. This writes `lang\template.txt` with all English texts.
2. Copy it to `lang\<code>.txt` (for example `fr.txt`) and save it as UTF-8.
3. At the top set `@code` (the language code, e.g. `fr`) and `@name` (the name shown in the list), then translate the text after each `=`.

```
@code = fr
@name = Français
title = Positions des icônes du bureau
confirm = Restaurer les positions depuis :\n{0}\n\nUne sauvegarde des positions actuelles sera faite d'abord.
```

Rules: lines starting with `#` are comments; keep `{0}`, `{1}`… as they are; `\n` is a new line and `\s` a space at the start or end of a text. Lines you leave out fall back to English. A file with the code `en` or `el` overrides the built-in text of that language. A language whose code matches the Windows language is picked automatically.

## How it works

- The program asks the desktop's own view (`IFolderView`, reached through the shell windows of the desktop) for every item: its position, its display name and its parsing path (`SHGetNameFromIDList`). Icons are moved with `SelectAndPositionItems`, in one call.
- The icon size comes from `IFolderView2`; the grid pitch is measured from the icon positions; the margins inside a cell are typical Explorer values (an estimate, shown in the preview only).
- Pictures come from the shell: the system icon with its shortcut overlay, and `IShellItemImageFactory` for real thumbnails of images and folders.
- The resolution and the display scale are measured in a temporary per-monitor-aware context, so they are real values even though the program itself is system-DPI-aware.

## Limitations

- The preview draws the primary screen only; icons placed on other monitors are drawn outside the screen frame.
- The adjustment of positions is an approximation: it keeps each icon's distance from the nearest edge in grid cells and moves an icon to a free neighbouring cell if two would land in the same one.
- Thumbnails depend on what Windows can produce; a folder or file may show a plain icon where Explorer shows a thumbnail.
- A shortcut whose target is missing shows a blank document icon. The log reports these as `(blank icon)` after a manual backup.
- Windows' own dialogs (message boxes, the file picker) stay in the light theme in dark mode.

## Antivirus and SmartScreen

The program no longer reads or writes the memory of other processes. The `.exe` you build yourself is not code-signed, so SmartScreen may ask for confirmation the first time, and some security software is wary of unsigned programs it has not seen before. If in doubt, read the source: it is a single file.

## Status

Version 1.0. Personal project, still being tested. Please report problems together with the matching lines from `DesktopIconPositions.log`.

## License

No license has been chosen yet.
