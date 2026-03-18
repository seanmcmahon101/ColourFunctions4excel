using System;
using System.Diagnostics;
using ExcelDna.Integration;

namespace ExcelColorFunctions.Functions.Core
{
    /// <summary>
    /// Provides AVGCOLOR and AVGFONTCOLOR worksheet functions.
    /// </summary>
    public static class AvgColorFunctions
    {
        /// <summary>
        /// Returns the average of cells whose background colour matches the reference cell.
        /// </summary>
        /// <param name="range">Range to average.</param>
        /// <param name="refCell">A cell whose background colour is used as the match colour.</param>
        /// <returns>Average of matching numeric values, or an Excel error.</returns>
        [ExcelFunction(
            Name = "AVGCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Averages cells whose background colour matches the reference cell.")]
        public static object AVGCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to average", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double[] values = FunctionBase.ResolveAndMatch(range, refCell, false);
                if (values == null)
                    return ExcelError.ExcelErrorRef;
                if (values.Length == 0)
                    return ExcelError.ExcelErrorDiv0;

                double sum = 0;
                foreach (double v in values)
                    sum += v;
                return sum / values.Length;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"AVGCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns the average of cells whose font colour matches the reference cell.
        /// </summary>
        /// <param name="range">Range to average.</param>
        /// <param name="refCell">A cell whose font colour is used as the match colour.</param>
        /// <returns>Average of matching numeric values, or an Excel error.</returns>
        [ExcelFunction(
            Name = "AVGFONTCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Averages cells whose font colour matches the reference cell.")]
        public static object AVGFONTCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to average", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double[] values = FunctionBase.ResolveAndMatch(range, refCell, true);
                if (values == null)
                    return ExcelError.ExcelErrorRef;
                if (values.Length == 0)
                    return ExcelError.ExcelErrorDiv0;

                double sum = 0;
                foreach (double v in values)
                    sum += v;
                return sum / values.Length;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"AVGFONTCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
