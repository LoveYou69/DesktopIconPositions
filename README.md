# Desktop Icon Positions

Save the positions of your Windows desktop icons and put them back when something scrambles them (a game changing the resolution, a monitor being unplugged, a remote session, a driver update…).

It reads the positions straight from Explorer's desktop and moves the icons back with the same mechanism, so **it does not touch the registry and does not restart Explorer**.

> 🇬🇷 Ελληνική περιγραφή: [README.el.md](README.el.md)

## Features

- **Save and restore** the position of every desktop icon. Backups are small, readable `.json` files.
- **Visual preview** of each backup: a scaled drawing of the desktop with the real icons, shortcut arrows and folder/image thumbnails, using the exact grid of your desktop. Hover an icon to see its name; open the enlarged window for the labels.
- **See what will change before you restore.** The preview compares the backup with the current desktop: green outline = new position, dashed orange = where the icon is now (with an arrow), dashed red = no longer on the desktop. A summary ("12 will move, 30 unchanged, 2 not on desktop") is also shown in the confirmation dialog, and nothing happens if everything is already in place.
- **Safety net:** a `Pre-restore` backup is made automatically before every restore.
- **Automatic backup at logon** (optional): runs silently without a window, waits for the desktop to load, skips the backup if nothing changed and keeps the newest 20.
- **English and Greek** user interface, picked from your Windows language and switchable with one button.
- **Portable:** everything lives next to the program (see [Files](#files)). The only thing outside the folder is the optional logon entry, which you control with a checkbox.
- Remembers the window position and size, the splitter position and the language.
- Writes an error log (`DesktopIconPositions.log`) next to the program when something goes wrong.

## Requirements

- 64-bit Windows 10 or 11
- .NET Framework 4.x (already part of Windows)
- Desktop setting **View ▸ Auto arrange icons must be off**, otherwise Windows does not allow icons to be placed freely (the program tells you if it is on)

Developed and tested on Windows 11 (64-bit). Other versions have not been tested.

## Build

No Visual Studio or SDK is needed. The build uses the VB compiler that ships with Windows.

1. Put these files in one folder: `DesktopIconPositions.vb`, `DesktopIconPositions.ico`, `app.manifest`, `build.bat`.
2. Run `build.bat`.
3. `DesktopIconPositions.exe` appears in the same folder.

If the build fails, the error lines are printed in the window.

## Use

| Button / option | What it does |
|---|---|
| **Save positions** | Saves the current layout as a new backup |
| **Restore selected** (or double-click) | Restores the selected backup after showing what will change |
| **Restore from file…** | Restores a `.json` backup from another folder |
| **Enlarge preview** (or double-click the picture) | Opens a large, resizable preview; `Esc` closes it |
| **Show changes vs. current desktop** | Turns the comparison overlay on or off |
| **Auto backup at every Windows logon** | Adds or removes the silent logon backup |
| **Open folder** / **Delete selected** | Manage the backups |

The splitter between the list and the preview can be dragged; the list keeps its width when the window is resized.

## Files

Everything is created next to `DesktopIconPositions.exe`:

```
DesktopIconPositions.exe
settings.json                 language, window position, splitter, comparison toggle
DesktopIconPositions.log      error log (created only when something goes wrong)
Backups\
    Icons 20261219_110101.json       manual backups
    Auto 20261219_093012.json        automatic backups (newest 20 kept)
    Pre-restore 20261219_112200.json taken before each restore
    icons.cache                      icon pictures shared by all backups
```

A backup looks like this:

```json
{
  "Created": "2026-12-19T11:01:01",
  "Screen": "2560x1440",
  "Icons": [ { "Name": "This PC", "X": 0, "Y": 0 }, ... ],
  "Layout": { "CellW": 93, "CellH": 121, "IconW": 56, "IconH": 56, "IconDX": 18, "IconDY": 4, "LabelDY": 66 }
}
```

Deleting `settings.json` resets the settings. Deleting `icons.cache` only removes the pictures; the next manual backup recreates them.

## How it works

- The desktop icons are the items of the `SysListView32` control inside Explorer's desktop window. The program finds it, reads each item's name and position with `LVM_GETITEMTEXT` / `LVM_GETITEMPOSITION` (using memory allocated inside the Explorer process) and restores positions with `LVM_SETITEMPOSITION`.
- The exact grid (cell size, icon size, label offset) comes from `LVM_GETITEMSPACING` and `LVM_GETITEMRECT`, so the preview matches your icon size and DPI.
- Pictures come from the shell: the system icon index with its shortcut overlay, and `IShellItemImageFactory` for real thumbnails of images and folders.
- Icons are matched **by display name**. If two icons share a name, the second is called `Name|2`, the third `Name|3`, … and the order in the list tells them apart.

## Limitations

- Matching is by name: a renamed icon is treated as a different icon. Icons that no longer exist are reported and skipped.
- Two icons with the same name are told apart by their order in the list. If their order changes between backup and restore, they can swap places.
- The preview draws the primary screen only; icons placed on other monitors are drawn outside the screen frame.
- Thumbnails depend on what Windows can produce; a folder or file may show a plain icon where Explorer shows a thumbnail.
- A shortcut whose target is missing shows a blank document icon (Explorer may still remember the old one). The log reports these as `(blank icon)` after a manual backup.
- Icon positions are in pixels: restoring a backup made at a different resolution or scale gives a different result (the program warns you).

## Antivirus and SmartScreen

The program reads and writes memory inside `explorer.exe` (`ReadProcessMemory` / `WriteProcessMemory`) to talk to the desktop list. Security software may flag this as suspicious behaviour even though it only does what is described above. The `.exe` you build yourself is not code-signed, so SmartScreen may ask for confirmation the first time. If in doubt, read the source: it is a single file.

## Status

Personal project, still being tested. Please report problems together with the matching lines from `DesktopIconPositions.log`.

## License

No license has been chosen yet.
