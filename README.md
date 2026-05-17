# ExcelToKML

**ExcelToKML** is a spreadsheet-based tool for creating **KML placemarks for Google Earth** from tables prepared in **Microsoft Excel** or **LibreOffice Calc**.

The repository contains two ready-to-use spreadsheet files:

| File              | Recommended use                        |
|-------------------|----------------------------------------|
| `ExcelToKML.xlsm` | Microsoft Excel, especially on Windows |
| `CalcToKML.ods`   | LibreOffice Calc, especially on Linux  |

Both files use the same template idea: fill in the `kml` worksheet, press the conversion button, and get a `.kml` file that can be opened in Google Earth or another KML-compatible GIS application.

---

## What the script does

The script reads placemark data from the spreadsheet and generates a KML file with:

- a root KML folder;
- optional subfolders for groups of placemarks;
- placemark names;
- latitude and longitude coordinates;
- placemark descriptions;
- custom label size and label color;
- custom icon URL, icon size and icon color;
- UTF-8 output.

The generated file is a standard KML document containing `<Folder>`, `<Placemark>`, `<Point>`, `<IconStyle>` and `<LabelStyle>` elements.

---

## Which file should I use?

### Windows / Microsoft Excel

Use:

```text
ExcelToKML.xlsm
```

This is the recommended option for Windows users. The workbook contains VBA macros and buttons on the `kml` sheet.

### Linux / LibreOffice Calc

Use:

```text
CalcToKML.ods
```

This is the recommended option for LibreOffice Calc users, especially on Linux.

> The original project note says that the LibreOffice Calc version should be used on Linux, while the Microsoft Excel version should be used on Windows to avoid encoding issues.

---

## Workbook structure

The main sheet is:

```text
kml
```

---

## Required settings

Before generating KML, fill in the following cells on the `kml` sheet:

| Cell |  Meaning                             | Example                                         |
|------|--------------------------------------|-------------------------------------------------|
| `G1` | Output KML file path and file name   | `C:\Temp\points.kml` or `/home/user/points.kml` |
| `G2` | Root folder name inside the KML file | `My Places`                                     |

If `G1` does not end with `.kml`, the script automatically appends `.kml`.

If `G1` or `G2` is empty, the script stops and shows an error message.

---

## Data table

Placemark data starts from row **5** on the `kml` sheet.

The script reads the range:

```text
C5:L100000
```

Only rows with both **latitude** and **longitude** filled in are exported.

### Column mapping

| Spreadsheet column | Header in template    | Required | Used for                                  |
|--------------------|-----------------------|----------|-------------------------------------------|
| `C`                | `Folder with labels`  | No       | Subfolder name inside the root KML folder |
| `D`                | `Label Name`          | No       | Placemark name                            |
| `E`                | `Width`               | Yes      | Latitude                                  |
| `F`                | `Longitude`           | Yes      | Longitude                                 |
| `G`                | `Label description`   | No       | Placemark description                     |
| `H`                | `Inscription / Size`  | No       | Label scale                               |
| `I`                | `Inscription / Color` | No       | Label color                               |
| `J`                | `Icon / Link`         | No       | Icon URL                                  |
| `K`                | `Icon / Size`         | No       | Icon scale                                |
| `L`                | `Icon / Color`        | No       | Icon color                                |

Columns `A` and `B` are marked as unused by the template and are not part of the KML generation logic.

---

## Minimal example

| Folder | Name   | Latitude    | Longitude   | Description     |
|--------|--------|-------------|-------------|-----------------|
| Cities | Moscow | `55.755864` | `37.617698` | Capital city    |
| Cities | Perm   | `58.010455` | `56.229443` | Regional center |

The spreadsheet stores coordinates as:

```text
latitude, longitude
```

KML itself writes coordinates as:

```text
longitude,latitude,0
```

The script handles this conversion automatically.

---

## Grouping placemarks into folders

Column `C` controls KML subfolders.

Rows with the same value in column `C` are placed into the same KML folder.

Example:

| C: Folder   | D: Name   |
|-------------|-----------|
| Perm region | Perm      |
| Perm region | Berezniki |
| Omsk region | Omsk      |

This generates a KML structure similar to:

```text
Root folder
├── Perm region
│   ├── Perm
│   └── Berezniki
└── Omsk region
    └── Omsk
```

If column `C` is empty, the placemark is written directly into the root folder.

---

## Coordinate validation

The script validates coordinates before export.

Latitude must be between:

```text
-90 and 90
```

Longitude must be between:

```text
-180 and 180
```

The script also accepts both comma and dot decimal separators in many cases and normalizes coordinates for KML output.

Examples:

```text
55.755864
55,755864
```

The final KML output uses dot decimals.

---

## Label settings

### Label size

Column `H` controls label scale.

Examples:

```text
1
1.4
0.6
```

If the value is empty, Google Earth uses its default label size.

### Label color

Column `I` controls label color.

KML colors are not written as normal HTML `RRGGBB` colors. KML uses:

```text
AABBGGRR
```

Where:

- `AA` = alpha / transparency
- `BB` = blue
- `GG` = green
- `RR` = red

Examples from the template:

```text
ffffffff
ff0000ff
ffffff00
```

---

## Icon settings

### Icon URL

Column `J` controls the icon URL.

Example:

```text
https://maps.google.com/mapfiles/kml/shapes/sunny.png
```

If the icon URL is empty, the script uses a default Google Maps white pushpin:

```text
https://maps.google.com/mapfiles/kml/pushpin/wht-pushpin.png
```

### Icon size

Column `K` controls icon scale.

Examples:

```text
1
1.3
1.8
```

### Icon color

Column `L` controls icon color in KML `AABBGGRR` format.

---

## Description text

Column `G` becomes the KML placemark description.

The script escapes `<` and `>` characters in descriptions so that they do not break the XML/KML structure.

---

## How to generate KML in Microsoft Excel

1. Download or clone the repository.
2. Open `ExcelToKML.xlsm` in Microsoft Excel.
3. Enable macros if Excel asks for permission.
4. Open the `kml` sheet.
5. Fill in `G1` with the output file path.
6. Fill in `G2` with the root KML folder name.
7. Fill rows starting from row 5.
8. Click the button:

```text
Create XML
```

There is also an information button:

```text
About script
```

After conversion, the script shows a message with:

- number of exported placemarks;
- number of generated folders;
- execution time in seconds.

---

## How to generate KML in LibreOffice Calc

1. Download or clone the repository.
2. Open `ExcelToKML.ods` in LibreOffice Calc.
3. Enable macros if LibreOffice asks for permission.
4. Open the `kml` sheet.
5. Fill in `G1` and `G2`.
6. Fill rows starting from row 5.
7. Run the conversion macro or press the conversion button if available.

Recommended environment:

```text
Linux + LibreOffice Calc
```

---

## Downloading the project

Clone with Git:

```bash
git clone https://github.com/afsutulov/ExcelToKML.git
cd ExcelToKML
```

Or download the repository as a ZIP file from GitHub:

```text
Code → Download ZIP
```

---

## Opening the generated KML

You can open the generated `.kml` file in:

- Google Earth Pro;
- Google Earth Web;
- Google My Maps;
- QGIS;
- other GIS tools with KML support.

---

## Troubleshooting

### The script says that G1 is empty

Fill cell `G1` on the `kml` sheet with the output KML path.

Example:

```text
C:\Temp\my_points.kml
```

or:

```text
/home/user/my_points.kml
```

### The script says that G2 is empty

Fill cell `G2` with the root folder name for the KML file.

### Placemark is not exported

Make sure both latitude and longitude are filled in.

Required columns:

```text
E = latitude
F = longitude
```

### Coordinates are rejected

Check coordinate ranges:

- latitude: `-90 ... 90`
- longitude: `-180 ... 180`

Also check decimal separators and spaces.

### Marker appears in the wrong place

Most likely latitude and longitude were swapped.

Spreadsheet order is:

```text
latitude | longitude
```

KML order is:

```text
longitude,latitude,0
```

The script writes the correct KML order, but the input columns must still be filled correctly.

### Colors look wrong

KML color format is:

```text
AABBGGRR
```

It is not the same as HTML `RRGGBB`.

### File is not saved

Possible reasons:

- output path in `G1` does not exist;
- the target directory is read-only;
- the file is already opened and locked;
- there is not enough disk space;
- macros do not have permission to write files.

---

## Notes for contributors

The core macro procedures are:

| Procedure        | Purpose                                                        |
|------------------|----------------------------------------------------------------|
| `About()`        | Shows a short information dialog                               |
| `CheckString()`  | Validates numeric coordinate values and coordinate ranges      |
| `ToXMLConvert()` | Reads spreadsheet rows, validates data and writes the KML file |

The Microsoft Excel workbook contains buttons linked to:

```text
About
ToXMLConvert
```

The conversion logic writes UTF-8 KML using a stream object and saves the generated XML to the file specified in `G1`.

---

## Project scope

ExcelToKML is intentionally simple.

It is not a full GIS platform and does not geocode addresses. It expects coordinates to already be present in the spreadsheet.

Its goal is focused and practical:

```text
spreadsheet rows → styled KML placemarks
```

---

## License

No license file is currently included in the repository. If you want to make the reuse terms explicit, add a license such as MIT, Apache-2.0, GPL, or another license that matches your goals.
