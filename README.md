# Danh-Tools

An Excel add-in written in VBA that adds a `DANH Tools` tab to the ribbon: sheets, charts, pivot tables, ranges, pictures and keyboard shortcuts. I built it for daily work and keep it here as part of my portfolio.

<img src="./Images/Screenshot 2023-07-29 174139.png" alt="The DANH Tools tab on the Excel ribbon">

- [Download](#download)
- [Installation](#installation)
- [Features](#features)
- [Shortcuts](#shortcuts)
- [Source code](#source-code)
- [Release notes](#release-notes)
- [Planned](#planned)
- [Contact](#contact)
- [Acknowledgments](#acknowledgments)
- [License](#license)

# Download

[<img src="./Images/icon.png" alt="Danh-Tools icon" width="50">](https://github.com/Duc-Anh-Ho/danh-tools/releases/latest)

Get `Danh-Tools-Installation.xlsb` from the [latest release](https://github.com/Duc-Anh-Ho/danh-tools/releases/latest).

# Installation

1. Right-click the downloaded file, choose **Properties**, tick **Unblock**, then press **OK**.

   <img src="./Images/Screenshot 2023-09-04 031733.png" alt="File properties before unblocking" width="300"> <img src="./Images/Screenshot 2023-09-04 031852.png" alt="File properties with Unblock ticked" width="300">

2. In Excel, open **File > Options > Trust Center > Trust Center Settings > Macro Settings**, enable macros and tick **Trust access to the VBA project object model**.
3. Open `Danh-Tools-Installation.xlsb`. The add-in installs itself.

To uninstall, press **Remove Addin** on the `DANH Tools` tab.

# Features

## Add-in

- **Auto installation:** open the installation file once and the add-in is installed.
- **Refresh Ribbon:** restores the tab and the shortcuts when something stops responding.
- **Remove Addin:** uninstalls the add-in.

## Sheets

- **Add sheets:** creates one sheet for each selected cell, named after the cell.
- **List sheets:** lists all sheet names in the current sheet; press again to remove the list.
- **Rename sheets:** type the new names next to the list and apply them all at once.
- **Show, hide, very hide:** changes the visibility of many sheets in one click.

## Charts

- **Hide error labels:** hides the labels of error values on the selected chart.
- **Show labels:** shows all labels again.

## Pivot tables

- **SYNC Pivot:** refreshes pivot tables automatically when the data changes. Undo is not available while it is on.

## VBA files

- **Import files, import all files:** loads VBA modules into the workbook.
- **Export all files:** saves every VBA module of the workbook to a folder.

## Ranges

- **Page breaks:** shows or hides page breaks in the current sheet or in all sheets.
- **Multiple replace:** finds and replaces many values at once, taken from selected ranges.
- **Bold first line:** makes the first line of each selected cell bold.
- **Invert color:** inverts the colors of the selected cells.
- **Highlight range:** highlights the row and column of the selection, with options for color, size, bold and transparency.

## Pictures

- **Arrange:** fits a picture or shape into the selected range.
- **Auto arrange:** fits each shape into the merged range it is dragged to.
- **Snip:** takes a screenshot and places it in the selected range.
- **Offset, lock the rate:** sets the margin and keeps the aspect ratio.

## View modes

- **Zen mode:** hides headings, tabs, gridlines, scroll bars, the status bar and the formula bar.
- **Zoom mode:** switches between 100% and zoom to selection.

## Network

- **Export Wi-Fi:** saves the Wi-Fi profiles stored on the computer to a txt, csv or json file.

# Shortcuts

| Shortcut | Action |
|---|---|
| Ctrl + Shift + C | Copy format |
| Ctrl + Shift + V | Paste format |
| Ctrl + Shift + Alt + V | Paste value |
| Ctrl + Tab | Next sheet |
| Ctrl + Shift + Tab | Previous sheet |
| Ctrl + M | Shapes move and size with cells |
| Ctrl + Shift + M | Shapes move but do not size with cells |
| Ctrl + Shift + Alt + M | Shapes do not move or size with cells |
| Ctrl + Del | Clear format |
| Ctrl + Shift + Del | Clear all |
| Shift + F12 | Copy the full name of the workbook |
| Ctrl + Shift + Alt + C | Copy the full name of the workbook (left hand) |
| Ctrl + Shift + S | Copy the path of the workbook |
| Ctrl + Shift + H | Multiple replace |
| F1 | Zoom mode (replaces Excel Help) |
| F11 | Zen mode |

# Source code

- [`xlwings/DANH-project`](./xlwings/DANH-project): the add-in code. It is ahead of the latest release.
- [`final-installation/CustomUI14.xml`](./final-installation/CustomUI14.xml): the ribbon definition.
- [`part-tools`](./part-tools): small standalone tools made before the add-in.
- [`vbe-theme-regedit`](./vbe-theme-regedit): dark and default color themes for the VBA editor.

# Release notes

## v2.3.4 - 2024/08/26

### Added

- Multiple replace feature, form and shortcut.
- Second shortcut to copy the full name of the workbook, for the left hand.
- Zoom mode and Zen mode, with shortcuts.

### Changed

- The workplace check also tests for an open window.

## v2.3.3 - 2023/10/01

### Added

- Shortcuts to clear the format only and to clear all.
- Shortcuts to copy the full name and the path of the active workbook.

### Changed

- Refresh Ribbon removes the custom shortcuts and adds them back.

### Removed

- The current mode in Excel's status bar, because of bugs.

# Planned

- Live ping monitor.
- Add and remove custom shortcuts.
- Custom undo and redo.
- User settings.
- Update check.

# Contact

- LinkedIn: [linkedin.com/in/meo658](https://www.linkedin.com/in/meo658)
- GitHub: [github.com/Duc-Anh-Ho](https://github.com/Duc-Anh-Ho)
- Facebook: [fb.com/meo658](https://www.fb.com/meo658)
- Email: meo658@yahoo.com, hoducanh123@outlook.com
- Project board: [Trello](https://trello.com/b/vYOUmHMM/danh-tools-kanban)

# Acknowledgments

- Author: D. Anh
- Mouse scroll in forms: [VBA-UserForm-MouseScroll](https://github.com/cristianbuse/VBA-UserForm-MouseScroll) by Ion Cristian Buse (MIT)

# License

Copyright (c) 2022 DANH
