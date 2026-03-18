using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Core
{
    /// <summary>
    /// Utility methods for working with Excel Range objects.
    /// </summary>
    public static class RangeHelper
    {
        /// <summary>
        /// Gets the numeric value of a cell, or null if the cell is empty, text, or error.
        /// </summary>
        /// <param name="cell">The Excel range cell.</param>
        /// <returns>The numeric value, or null.</returns>
        public static double? GetNumericValue(Range cell)
        {
            try
            {
                object val = cell.Value2;
                if (val == null)
                    return null;
                if (val is double d)
                    return d;
                if (val is int i)
                    return i;
                if (val is bool b)
                    return b ? 1.0 : 0.0;
                return null;
            }
            catch (COMException ex)
            {
                Debug.WriteLine($"GetNumericValue COM error: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Determines whether a cell contains a numeric value suitable for aggregation.
        /// </summary>
        /// <param name="cell">The Excel range cell.</param>
        /// <returns>True if the cell has a numeric value.</returns>
        public static bool IsValidForAggregation(Range cell)
        {
            return GetNumericValue(cell) != null;
        }

        /// <summary>
        /// Iterates all individual cells in a range, handling multi-area ranges.
        /// </summary>
        /// <param name="range">The Excel range to iterate.</param>
        /// <returns>An enumerable of individual cell Range objects.</returns>
        public static IEnumerable<Range> IterateCells(Range range)
        {
            foreach (Range area in range.Areas)
            {
                foreach (Range cell in area.Cells)
                {
                    yield return cell;
                }
            }
        }

        /// <summary>
        /// Gets a unique address string for a cell in "SheetName!Address" format.
        /// </summary>
        /// <param name="cell">The Excel range cell.</param>
        /// <returns>The cell address string.</returns>
        public static string GetCellAddress(Range cell)
        {
            try
            {
                return $"{cell.Worksheet.Name}!{cell.Address}";
            }
            catch (COMException ex)
            {
                Debug.WriteLine($"GetCellAddress COM error: {ex.Message}");
                return cell.Address ?? "Unknown";
            }
        }
    }
}
