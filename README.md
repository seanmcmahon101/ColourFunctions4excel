# Colour Functions for Excel

An Excel add-in that provides worksheet functions for summing, counting, averaging, and analysing cells based on their background or font colour.

Built with [Excel-DNA](https://excel-dna.net/) targeting .NET Framework 4.7.2.

## Functions

### Core Colour Functions

| Function | Description |
|---|---|
| `SUMCOLOR` | Sum cells matching a background colour |
| `SUMFONTCOLOR` | Sum cells matching a font colour |
| `SUMCOLORIF` | Sum colour-matched cells that also meet criteria |
| `AVGCOLOR` | Average cells matching a background colour |
| `AVGFONTCOLOR` | Average cells matching a font colour |
| `COUNTCOLOR` | Count cells matching a background colour |
| `COUNTFONTCOLOR` | Count cells matching a font colour |
| `COUNTCOLORIF` | Count colour-matched cells that also meet criteria |
| `MINCOLOR` | Minimum of colour-matched cells |
| `MAXCOLOR` | Maximum of colour-matched cells |
| `LARGECOLOR` | k-th largest value among colour-matched cells |
| `SMALLCOLOR` | k-th smallest value among colour-matched cells |
| `MEDIANCOLOR` | Median of colour-matched cells |
| `STDEVCOLOR` | Standard deviation of colour-matched cells |
| `PRODUCTCOLOR` | Product of colour-matched cells |
| `COLORRANK` | Rank a value among colour-matched cells |

### Conditional Format Functions

| Function | Description |
|---|---|
| `SUMCOLORCF` | Sum cells by their evaluated conditional format colour |
| `COUNTCOLORCF` | Count cells by their evaluated conditional format colour |

### Utility Functions

| Function | Description |
|---|---|
| `GETBGCOLOR` | Returns the hex colour code of a cell's background (e.g. `#FFFF00`) |
| `GETFONTCOLOR` | Returns the hex colour code of a cell's font |
| `ISCOLOR` | Tests whether a cell's background matches a reference cell |

## Usage

Most functions follow the same pattern:

```
=SUMCOLOR(data_range, ref_cell)
```

- **data_range** - the range of cells to evaluate
- **ref_cell** - a cell filled with the colour you want to match

You can also pass a hex colour string directly: `=SUMCOLOR(A1:A100, "#FF0000")`

## Installation

1. Go to [Releases](../../releases) and download the XLL for your Excel version:
   - **64-bit Excel** (most common): `ColorFunctionsAddIn64-packed.xll`
   - **32-bit Excel**: `ColorFunctionsAddIn-packed.xll`
2. Save the file somewhere permanent (e.g. `Documents`).
3. Open Excel, go to **File > Options > Add-ins**.
4. At the bottom, set the dropdown to **Excel Add-ins** and click **Go**.
5. Click **Browse**, select the downloaded `.xll` file, and click **OK**.

A **Colour Functions** tab will appear on the ribbon with a button to force-recalculate colour functions.

> **Tip:** If Excel blocks the file, right-click the `.xll` in File Explorer, open **Properties**, and tick **Unblock**.

## Building from Source

Requires the .NET SDK with .NET Framework 4.7.2 targeting pack.

```
dotnet build src/ExcelColorFunctions/ExcelColorFunctions.csproj -c Release
```

Output XLLs are in `src/ExcelColorFunctions/bin/Release/net472/publish/`.

### Running Tests

```
dotnet test tests/ExcelColorFunctions.Tests/ExcelColorFunctions.Tests.csproj -c Release
```
