using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelColorFunctions.Core;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Functions.Utility
{
    /// <summary>
    /// Provides GETBGCOLOR, GETFONTCOLOR, and ISCOLOR utility worksheet functions.
    /// </summary>
    public static class ColorInfoFunctions
    {
        /// <summary>
        /// Returns the HTML hex string of a cell's background colour.
        /// </summary>
        /// <param name="cell">The cell to inspect.</param>
        /// <returns>Hex colour string e.g. "#FFFF00", or "#NONE" if no fill.</returns>
        [ExcelFunction(
            Name = "GETBGCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the HTML hex string of a cell's background colour.")]
        public static object GETBGCOLOR(
            [ExcelArgument(Name = "cell", Description = "Cell to inspect", AllowReference = true)] object cell)
        {
            try
            {
                Range excelCell = FunctionBase.ResolveRange(cell);
                if (excelCell == null)
                    return ExcelError.ExcelErrorRef;

                try
                {
                    int color = FunctionBase.Cache.GetBg(excelCell);
                    return ColorMatcher.ColorToHex(color);
                }
                finally
                {
                    Marshal.ReleaseComObject(excelCell);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"GETBGCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns the HTML hex string of a cell's font colour.
        /// </summary>
        /// <param name="cell">The cell to inspect.</param>
        /// <returns>Hex colour string of the font colour.</returns>
        [ExcelFunction(
            Name = "GETFONTCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the HTML hex string of a cell's font colour.")]
        public static object GETFONTCOLOR(
            [ExcelArgument(Name = "cell", Description = "Cell to inspect", AllowReference = true)] object cell)
        {
            try
            {
                Range excelCell = FunctionBase.ResolveRange(cell);
                if (excelCell == null)
                    return ExcelError.ExcelErrorRef;

                try
                {
                    int color = FunctionBase.Cache.GetFont(excelCell);
                    return ColorMatcher.ColorToHex(color);
                }
                finally
                {
                    Marshal.ReleaseComObject(excelCell);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"GETFONTCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns TRUE if the cell's background colour matches the reference cell's background colour.
        /// </summary>
        /// <param name="cell">The cell to check.</param>
        /// <param name="refCell">The reference colour cell.</param>
        /// <returns>True if colours match.</returns>
        [ExcelFunction(
            Name = "ISCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns TRUE if cell background matches reference cell background.")]
        public static object ISCOLOR(
            [ExcelArgument(Name = "cell", Description = "Cell to check", AllowReference = true)] object cell,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell)
        {
            try
            {
                Range excelCell = FunctionBase.ResolveRange(cell);
                Range refRange = FunctionBase.ResolveRange(refCell);
                if (excelCell == null || refRange == null)
                    return ExcelError.ExcelErrorRef;

                try
                {
                    int cellColor = FunctionBase.Cache.GetBg(excelCell);
                    int refColor = FunctionBase.Cache.GetBg(refRange);
                    return ColorMatcher.ColorsMatch(cellColor, refColor);
                }
                finally
                {
                    Marshal.ReleaseComObject(excelCell);
                    Marshal.ReleaseComObject(refRange);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"ISCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
