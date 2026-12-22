# DWG + PDF Renamer

A free Windows app that renames **DWG** and **PDF** drawings in one run. It takes the sheet numbers, titles and revisions from a sheet list exported from **SSMPropEditor** (Excel `.xls`). **AutoCAD is not needed** to run it.

![DWG + PDF Renamer window: folders, rename pattern and a preview log](docs/screenshot.png)

## Download

1. Get **`DWG+PDFRenamer-portable.zip`** from the [latest release](https://github.com/Merowingus/DWG-PDF-Renamer/releases/latest).
2. Unzip it and run **`DWG+PDFRenamer.exe`**. There is nothing to install, and Python is not needed.

The app is not code-signed yet, so Windows may show an "unknown publisher" warning. You can compare your download with `SHA256SUMS.txt` in the release.

## Prepare the sheet list

1. Open your sheet set (`.dst`) in [SSMPropEditor](https://www.jtbworld.com/ssmpropeditor), a separate program by JTB World.
2. Choose **Export → Export Sheet Data To Excel File**.
3. Save the `.xls` file. The app reads the sheet numbers, titles, revisions and file names from it.

## Use the app

### Folders

Pick every path with its **Browse...** button.

| Field | What it is for |
|-------|----------------|
| **Sheet Set Export (.xls)** | The file exported from SSMPropEditor. |
| **DWG Source** | The folder with the original `.dwg` files. |
| **DWG Destination** | Where the result goes. If set, files are **copied** there under the new name and the originals stay unchanged. If empty, files are **renamed in place**. |
| **PDF Source** / **PDF Destination** | The same for `.pdf` files. |

Destination folders must already exist. The app does not create them.

### Rename pattern

- **Available fields** are on the left: sheet number, name, sheet title, revision and revision date. The fields used in the **file name** are on the right.
- The order from top to bottom on the right is the order from left to right in the file name.
- **Add →**, **← Remove**, **↑ Up** and **↓ Down** change the fields and their order.
- **Separator** goes between the parts exactly as you type it. The default is one space. If it is empty, the parts are joined with nothing between them.

### Preview, then run

1. Leave **Preview only (no file changes)** on and click **Run**. The log shows every new name, and no file is touched.
2. When the names look right, turn the preview off and click **Run** again.

If a DWG or PDF is not found, the log says so and the app continues with the next one. A summary appears at the end.

File names cannot contain `\ / : * ? " < > |`. If your sheet data has these characters, correct the data or change the pattern.

## Run from source

You need Python 3 on Windows.

```text
pip install -r requirements.txt
python rename_drawings.py
```

`DWG+PDFRenamer.bat` does the same with a double-click. If `DWG+PDFRenamer.exe` is in the same folder, it starts that instead.

## Build the exe

```text
pip install -r requirements-build.txt
powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1
```

The result is `Portable\DWG+PDFRenamer.exe`. To build an optional Windows installer, see [installer/README.txt](installer/README.txt).

---

Publisher: Merowingus. Icon designed by juicy_fish.
