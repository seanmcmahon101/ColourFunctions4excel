using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using ExcelColorFunctions.Core;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Functions
{
    /// <summary>
    /// Shared constants, helpers, and singleton cache for all colour functions.
    /// </summary>
    public static class FunctionBase
    {
        /// <summary>Function category name for the Excel Function Wizard.</summary>
        public const string CATEGORY = "Colour Functions";

        /// <summary>Help text for the reference cell parameter.</summary>
        public const string REF_CELL_HELP = "A cell whose background colour is used as the match colour. Fill this cell with the colour you want to match.";

        /// <summary>Shared thread-safe colour cache singleton.</summary>
        public static readonly ColorCache Cache = new ColorCache();

        /// <summary>
        /// Gets all numeric values from cells in range whose colour matches the reference cell.
        /// </summary>
        /// <param name="range">The 2D array from ExcelDna representing the range.</param>
        /// <param name="refCell">The reference cell object (ExcelReference, string hex, etc.).</param>
        /// <param name="useFontColor">If true, match font colour; otherwise match background colour.</param>
        /// <returns>Array of matched numeric values.</returns>
        public static double[] GetMatchingValues(object[,] range, object refCell, bool useFontColor = false)
        {
            int refColor = ResolveRefColor(refCell, useFontColor);
            if (refColor == int.MinValue)
                return null;

            var app = (Application)ExcelDnaUtil.Application;
            ExcelReference rangeRef = GetRangeReference(range);
            if (rangeRef == null)
                return null;

            Range excelRange = app.Range[
                XlCall.Excel(XlCall.xlfReftext, rangeRef, true) as string];

            var values = new List<double>();
            try
            {
                foreach (Range cell in RangeHelper.IterateCells(excelRange))
                {
                    try
                    {
                        int cellColor = useFontColor ? Cache.GetFont(cell) : Cache.GetBg(cell);
                        if (ColorMatcher.ColorsMatch(cellColor, refColor))
                        {
                            double? val = RangeHelper.GetNumericValue(cell);
                            if (val.HasValue)
                                values.Add(val.Value);
                        }
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(cell);
                    }
                }
            }
            finally
            {
                Marshal.ReleaseComObject(excelRange);
            }

            return values.ToArray();
        }

        /// <summary>
        /// Gets all cells from range whose colour matches the reference cell (including non-numeric).
        /// Returns a list of (value, isNumeric, numericValue) tuples for counting purposes.
        /// </summary>
        public static int GetMatchingCellCount(object[,] range, object refCell, bool useFontColor = false)
        {
            int refColor = ResolveRefColor(refCell, useFontColor);
            if (refColor == int.MinValue)
                return -1;

            var app = (Application)ExcelDnaUtil.Application;
            ExcelReference rangeRef = GetRangeReference(range);
            if (rangeRef == null)
                return -1;

            Range excelRange = app.Range[
                XlCall.Excel(XlCall.xlfReftext, rangeRef, true) as string];

            int count = 0;
            try
            {
                foreach (Range cell in RangeHelper.IterateCells(excelRange))
                {
                    try
                    {
                        int cellColor = useFontColor ? Cache.GetFont(cell) : Cache.GetBg(cell);
                        if (ColorMatcher.ColorsMatch(cellColor, refColor))
                            count++;
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(cell);
                    }
                }
            }
            finally
            {
                Marshal.ReleaseComObject(excelRange);
            }

            return count;
        }

        /// <summary>
        /// Resolves the reference cell parameter to a BGR colour integer.
        /// </summary>
        /// <param name="refCell">The reference cell object.</param>
        /// <param name="useFontColor">If true, get font colour; otherwise background colour.</param>
        /// <returns>BGR colour integer, or int.MinValue if resolution failed.</returns>
        public static int ResolveRefColor(object refCell, bool useFontColor = false)
        {
            try
            {
                if (refCell is ExcelError)
                    return int.MinValue;

                if (refCell is string hex)
                {
                    try
                    {
                        return ColorMatcher.HexToColor(hex);
                    }
                    catch (ArgumentException)
                    {
                        return int.MinValue;
                    }
                }

                if (refCell is ExcelReference excelRef)
                {
                    Range refRange = ResolveRange(refCell);
                    if (refRange == null)
                        return int.MinValue;
                    try
                    {
                        return useFontColor ? Cache.GetFont(refRange) : Cache.GetBg(refRange);
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(refRange);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"ResolveRefColor error: {ex.Message}");
            }

            return int.MinValue;
        }

        /// <summary>
        /// Attempts to get the ExcelReference for a range parameter.
        /// </summary>
        private static ExcelReference GetRangeReference(object[,] range)
        {
            try
            {
                var caller = XlCall.Excel(XlCall.xlfCaller) as ExcelReference;
                // The range object itself isn't directly an ExcelReference from the array.
                // We need to get it from the calling context. ExcelDna passes arrays by value.
                // The actual reference must be obtained differently.
                return null;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Resolves an object[,] range parameter and reference cell to matched values.
        /// This is the primary entry point for aggregate functions.
        /// </summary>
        public static double[] ResolveAndMatch(
            [ExcelArgument(AllowReference = true)] object range,
            object refCell,
            bool useFontColor = false)
        {
            int refColor = ResolveRefColor(refCell, useFontColor);
            if (refColor == int.MinValue)
                return null;

            Range excelRange = ResolveRange(range);
            if (excelRange == null)
                return null;

            var values = new List<double>();
            try
            {
                foreach (Range cell in RangeHelper.IterateCells(excelRange))
                {
                    try
                    {
                        int cellColor = useFontColor ? Cache.GetFont(cell) : Cache.GetBg(cell);
                        if (ColorMatcher.ColorsMatch(cellColor, refColor))
                        {
                            double? val = RangeHelper.GetNumericValue(cell);
                            if (val.HasValue)
                                values.Add(val.Value);
                        }
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(cell);
                    }
                }
            }
            finally
            {
                Marshal.ReleaseComObject(excelRange);
            }

            return values.ToArray();
        }

        /// <summary>
        /// Counts all cells (including non-numeric) whose colour matches the reference.
        /// </summary>
        public static int ResolveAndCount(object range, object refCell, bool useFontColor = false)
        {
            int refColor = ResolveRefColor(refCell, useFontColor);
            if (refColor == int.MinValue)
                return -1;

            Range excelRange = ResolveRange(range);
            if (excelRange == null)
                return -1;

            int count = 0;
            try
            {
                foreach (Range cell in RangeHelper.IterateCells(excelRange))
                {
                    try
                    {
                        int cellColor = useFontColor ? Cache.GetFont(cell) : Cache.GetBg(cell);
                        if (ColorMatcher.ColorsMatch(cellColor, refColor))
                            count++;
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(cell);
                    }
                }
            }
            finally
            {
                Marshal.ReleaseComObject(excelRange);
            }

            return count;
        }

        /// <summary>
        /// Resolves an ExcelReference object to an Excel Range, handling multi-area references.
        /// </summary>
        public static Range ResolveRange(object rangeObj)
        {
            try
            {
                if (rangeObj is ExcelReference excelRef)
                {
                    var app = (Application)ExcelDnaUtil.Application;

                    // Get the worksheet from the ExcelReference
                    string sheetRef = (string)XlCall.Excel(XlCall.xlSheetNm, excelRef);
                    // sheetRef format: "[Book1]Sheet1" — extract just the sheet name
                    string sheetName = sheetRef;
                    int closeBracket = sheetRef.LastIndexOf(']');
                    if (closeBracket >= 0)
                        sheetName = sheetRef.Substring(closeBracket + 1);

                    Worksheet sheet = app.Sheets[sheetName] as Worksheet;
                    if (sheet == null)
                        return null;

                    // Handle multi-area references
                    var innerRefs = excelRef.InnerReferences;
                    Range result = ExcelRefToRange(sheet, innerRefs.Count > 0 ? innerRefs[0] : excelRef);

                    for (int i = 1; i < innerRefs.Count; i++)
                    {
                        Range area = ExcelRefToRange(sheet, innerRefs[i]);
                        Range combined = app.Union(result, area);
                        Marshal.ReleaseComObject(result);
                        Marshal.ReleaseComObject(area);
                        result = combined;
                    }

                    return result;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"ResolveRange error: {ex.Message}");
            }
            return null;
        }

        /// <summary>
        /// Converts a single ExcelReference (no inner refs) to a COM Range on the given sheet.
        /// </summary>
        private static Range ExcelRefToRange(Worksheet sheet, ExcelReference excelRef)
        {
            // ExcelReference is 0-based; Excel COM is 1-based
            Range topLeft = (Range)sheet.Cells[excelRef.RowFirst + 1, excelRef.ColumnFirst + 1];
            Range bottomRight = (Range)sheet.Cells[excelRef.RowLast + 1, excelRef.ColumnLast + 1];
            Range result = sheet.Range[topLeft, bottomRight];
            Marshal.ReleaseComObject(topLeft);
            Marshal.ReleaseComObject(bottomRight);
            return result;
        }

        /// <summary>
        /// Evaluates criteria against a cell value. Supports numbers, text, wildcards, and comparisons.
        /// </summary>
        /// <param name="cellValue">The value of the cell to test.</param>
        /// <param name="criteria">The criteria to match against.</param>
        /// <returns>True if the criteria is met.</returns>
        public static bool MeetsCriteria(object cellValue, object criteria)
        {
            if (cellValue == null || criteria == null)
                return false;

            if (criteria is double critNum)
            {
                if (cellValue is double cellNum)
                    return cellNum == critNum;
                return false;
            }

            string critStr = criteria.ToString();
            if (string.IsNullOrEmpty(critStr))
                return false;

            // Check for comparison operators
            if (critStr.StartsWith(">="))
                return CompareNumeric(cellValue, critStr.Substring(2), (a, b) => a >= b);
            if (critStr.StartsWith("<="))
                return CompareNumeric(cellValue, critStr.Substring(2), (a, b) => a <= b);
            if (critStr.StartsWith("<>"))
                return CompareNotEqual(cellValue, critStr.Substring(2));
            if (critStr.StartsWith(">"))
                return CompareNumeric(cellValue, critStr.Substring(1), (a, b) => a > b);
            if (critStr.StartsWith("<"))
                return CompareNumeric(cellValue, critStr.Substring(1), (a, b) => a < b);
            if (critStr.StartsWith("="))
            {
                string equalVal = critStr.Substring(1);
                if (double.TryParse(equalVal, out double eqNum) && cellValue is double cNum)
                    return cNum == eqNum;
                return string.Equals(cellValue?.ToString(), equalVal, StringComparison.OrdinalIgnoreCase);
            }

            // Wildcard match
            if (critStr.Contains("*") || critStr.Contains("?"))
            {
                string pattern = "^" + Regex.Escape(critStr)
                    .Replace("\\*", ".*")
                    .Replace("\\?", ".") + "$";
                return Regex.IsMatch(cellValue?.ToString() ?? "", pattern, RegexOptions.IgnoreCase);
            }

            // Exact text match
            if (double.TryParse(critStr, out double numCrit) && cellValue is double cellD)
                return cellD == numCrit;

            return string.Equals(cellValue?.ToString(), critStr, StringComparison.OrdinalIgnoreCase);
        }

        private static bool CompareNumeric(object cellValue, string threshold, Func<double, double, bool> comparer)
        {
            if (cellValue is double cellNum && double.TryParse(threshold, out double threshNum))
                return comparer(cellNum, threshNum);
            return false;
        }

        private static bool CompareNotEqual(object cellValue, string compareVal)
        {
            if (double.TryParse(compareVal, out double num) && cellValue is double cellNum)
                return cellNum != num;
            return !string.Equals(cellValue?.ToString(), compareVal, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Gets matched values with criteria filtering for SUMCOLORIF / COUNTCOLORIF.
        /// </summary>
        public static double[] ResolveMatchAndFilter(
            object range, object refCell, object criteriaRange, object criteria, bool useFontColor = false)
        {
            int refColor = ResolveRefColor(refCell, useFontColor);
            if (refColor == int.MinValue)
                return null;

            Range excelRng = ResolveRange(range);
            Range critRng = ResolveRange(criteriaRange);
            if (excelRng == null || critRng == null)
                return null;

            try
            {
                if (excelRng.Rows.Count != critRng.Rows.Count || excelRng.Columns.Count != critRng.Columns.Count)
                    return new double[0]; // Dimensions mismatch marker - caller checks

                var values = new List<double>();
                var rangeCells = new List<Range>();
                var critCells = new List<Range>();

                foreach (Range cell in RangeHelper.IterateCells(excelRng))
                    rangeCells.Add(cell);
                foreach (Range cell in RangeHelper.IterateCells(critRng))
                    critCells.Add(cell);

                object critValue = null;
                if (criteria is ExcelReference critRef)
                {
                    Range critCell = ResolveRange(criteria);
                    if (critCell != null)
                    {
                        critValue = critCell.Value2;
                        Marshal.ReleaseComObject(critCell);
                    }
                }
                else
                {
                    critValue = criteria;
                }

                for (int i = 0; i < rangeCells.Count && i < critCells.Count; i++)
                {
                    try
                    {
                        int cellColor = useFontColor ? Cache.GetFont(rangeCells[i]) : Cache.GetBg(rangeCells[i]);
                        if (ColorMatcher.ColorsMatch(cellColor, refColor))
                        {
                            object critCellValue = critCells[i].Value2;
                            if (MeetsCriteria(critCellValue, critValue))
                            {
                                double? val = RangeHelper.GetNumericValue(rangeCells[i]);
                                if (val.HasValue)
                                    values.Add(val.Value);
                            }
                        }
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(rangeCells[i]);
                        Marshal.ReleaseComObject(critCells[i]);
                    }
                }

                return values.ToArray();
            }
            finally
            {
                Marshal.ReleaseComObject(excelRng);
                Marshal.ReleaseComObject(critRng);
            }
        }

        /// <summary>
        /// Counts colour-matched cells that also meet criteria (includes non-numeric cells).
        /// </summary>
        public static int ResolveCountAndFilter(
            object range, object refCell, object criteriaRange, object criteria, bool useFontColor = false)
        {
            int refColor = ResolveRefColor(refCell, useFontColor);
            if (refColor == int.MinValue)
                return -1;

            Range excelRng = ResolveRange(range);
            Range critRng = ResolveRange(criteriaRange);
            if (excelRng == null || critRng == null)
                return -1;

            try
            {
                if (excelRng.Rows.Count != critRng.Rows.Count || excelRng.Columns.Count != critRng.Columns.Count)
                    return -2; // Dimensions mismatch

                int count = 0;
                var rangeCells = new List<Range>();
                var critCells = new List<Range>();

                foreach (Range cell in RangeHelper.IterateCells(excelRng))
                    rangeCells.Add(cell);
                foreach (Range cell in RangeHelper.IterateCells(critRng))
                    critCells.Add(cell);

                object critValue = null;
                if (criteria is ExcelReference critRef)
                {
                    Range critCell = ResolveRange(criteria);
                    if (critCell != null)
                    {
                        critValue = critCell.Value2;
                        Marshal.ReleaseComObject(critCell);
                    }
                }
                else
                {
                    critValue = criteria;
                }

                for (int i = 0; i < rangeCells.Count && i < critCells.Count; i++)
                {
                    try
                    {
                        int cellColor = useFontColor ? Cache.GetFont(rangeCells[i]) : Cache.GetBg(rangeCells[i]);
                        if (ColorMatcher.ColorsMatch(cellColor, refColor))
                        {
                            object critCellValue = critCells[i].Value2;
                            if (MeetsCriteria(critCellValue, critValue))
                                count++;
                        }
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(rangeCells[i]);
                        Marshal.ReleaseComObject(critCells[i]);
                    }
                }

                return count;
            }
            finally
            {
                Marshal.ReleaseComObject(excelRng);
                Marshal.ReleaseComObject(critRng);
            }
        }
    }
}
