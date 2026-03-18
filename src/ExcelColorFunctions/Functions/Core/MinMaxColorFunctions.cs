using System;
using System.Diagnostics;
using System.Linq;
using ExcelDna.Integration;

namespace ExcelColorFunctions.Functions.Core
{
    /// <summary>
    /// Provides MINCOLOR, MAXCOLOR, LARGECOLOR, and SMALLCOLOR worksheet functions.
    /// </summary>
    public static class MinMaxColorFunctions
    {
        /// <summary>
        /// Returns the minimum value among cells whose background colour matches the reference cell.
        /// </summary>
        [ExcelFunction(
            Name = "MINCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the minimum of colour-matched cells.")]
        public static object MINCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to evaluate", AllowReference = true)] object range,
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
                    return ExcelError.ExcelErrorNum;

                return values.Min();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"MINCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns the maximum value among cells whose background colour matches the reference cell.
        /// </summary>
        [ExcelFunction(
            Name = "MAXCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the maximum of colour-matched cells.")]
        public static object MAXCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to evaluate", AllowReference = true)] object range,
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
                    return ExcelError.ExcelErrorNum;

                return values.Max();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"MAXCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns the k-th largest value among colour-matched cells.
        /// </summary>
        /// <param name="range">Range to evaluate.</param>
        /// <param name="refCell">Reference colour cell.</param>
        /// <param name="k">1-based rank (1 = largest).</param>
        /// <returns>The k-th largest value, or an Excel error.</returns>
        [ExcelFunction(
            Name = "LARGECOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the k-th largest value among colour-matched cells.")]
        public static object LARGECOLOR(
            [ExcelArgument(Name = "range", Description = "Range to evaluate", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell,
            [ExcelArgument(Name = "k", Description = "Rank (1 = largest)")] object k)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double[] values = FunctionBase.ResolveAndMatch(range, refCell, false);
                if (values == null)
                    return ExcelError.ExcelErrorRef;

                int kInt = Convert.ToInt32(k);
                if (kInt < 1 || kInt > values.Length)
                    return ExcelError.ExcelErrorNum;

                Array.Sort(values);
                Array.Reverse(values);
                return values[kInt - 1];
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"LARGECOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns the k-th smallest value among colour-matched cells.
        /// </summary>
        /// <param name="range">Range to evaluate.</param>
        /// <param name="refCell">Reference colour cell.</param>
        /// <param name="k">1-based rank (1 = smallest).</param>
        /// <returns>The k-th smallest value, or an Excel error.</returns>
        [ExcelFunction(
            Name = "SMALLCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the k-th smallest value among colour-matched cells.")]
        public static object SMALLCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to evaluate", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell,
            [ExcelArgument(Name = "k", Description = "Rank (1 = smallest)")] object k)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double[] values = FunctionBase.ResolveAndMatch(range, refCell, false);
                if (values == null)
                    return ExcelError.ExcelErrorRef;

                int kInt = Convert.ToInt32(k);
                if (kInt < 1 || kInt > values.Length)
                    return ExcelError.ExcelErrorNum;

                Array.Sort(values);
                return values[kInt - 1];
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SMALLCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
