using System;
using System.Diagnostics;
using System.Linq;
using ExcelDna.Integration;

namespace ExcelColorFunctions.Functions.Core
{
    /// <summary>
    /// Provides MEDIANCOLOR, STDEVCOLOR, and PRODUCTCOLOR worksheet functions.
    /// </summary>
    public static class StatColorFunctions
    {
        /// <summary>
        /// Returns the median of cells whose background colour matches the reference cell.
        /// </summary>
        [ExcelFunction(
            Name = "MEDIANCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the median of colour-matched cells.")]
        public static object MEDIANCOLOR(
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

                Array.Sort(values);
                int mid = values.Length / 2;
                if (values.Length % 2 == 0)
                    return (values[mid - 1] + values[mid]) / 2.0;
                return values[mid];
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"MEDIANCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns the sample standard deviation of cells whose background colour matches the reference cell.
        /// </summary>
        [ExcelFunction(
            Name = "STDEVCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the sample standard deviation of colour-matched cells.")]
        public static object STDEVCOLOR(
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
                if (values.Length < 2)
                    return ExcelError.ExcelErrorDiv0;

                double mean = values.Average();
                double sumSquares = 0;
                foreach (double v in values)
                    sumSquares += (v - mean) * (v - mean);

                return Math.Sqrt(sumSquares / (values.Length - 1));
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"STDEVCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Returns the product of cells whose background colour matches the reference cell.
        /// </summary>
        [ExcelFunction(
            Name = "PRODUCTCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Returns the product of colour-matched cells.")]
        public static object PRODUCTCOLOR(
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
                    return 1.0;

                double product = 1.0;
                foreach (double v in values)
                    product *= v;
                return product;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"PRODUCTCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
