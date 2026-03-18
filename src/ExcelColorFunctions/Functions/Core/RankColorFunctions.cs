using System;
using System.Diagnostics;
using System.Linq;
using ExcelDna.Integration;

namespace ExcelColorFunctions.Functions.Core
{
    /// <summary>
    /// Provides the COLORRANK worksheet function.
    /// </summary>
    public static class RankColorFunctions
    {
        /// <summary>
        /// Ranks a value among colour-matched cells.
        /// </summary>
        /// <param name="cellValue">The value to rank.</param>
        /// <param name="range">The full range of values.</param>
        /// <param name="refCell">Colour reference cell.</param>
        /// <param name="order">0 = descending (default), 1 = ascending.</param>
        /// <returns>The rank, or an Excel error.</returns>
        [ExcelFunction(
            Name = "COLORRANK",
            Category = FunctionBase.CATEGORY,
            Description = "Ranks a value among colour-matched cells.")]
        public static object COLORRANK(
            [ExcelArgument(Name = "cell_value", Description = "The value to rank")] object cellValue,
            [ExcelArgument(Name = "range", Description = "Range containing values", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell,
            [ExcelArgument(Name = "order", Description = "0 = descending (default), 1 = ascending")] object order)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double targetValue;
                if (cellValue is double d)
                    targetValue = d;
                else if (cellValue is ExcelReference cellRef)
                {
                    Microsoft.Office.Interop.Excel.Range cellRange = FunctionBase.ResolveRange(cellValue);
                    if (cellRange == null)
                        return ExcelError.ExcelErrorRef;
                    object val = cellRange.Value2;
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(cellRange);
                    if (val is double dv)
                        targetValue = dv;
                    else
                        return ExcelError.ExcelErrorNA;
                }
                else
                    return ExcelError.ExcelErrorNA;

                double[] values = FunctionBase.ResolveAndMatch(range, refCell, false);
                if (values == null)
                    return ExcelError.ExcelErrorRef;

                bool found = values.Any(v => v == targetValue);
                if (!found)
                    return ExcelError.ExcelErrorNA;

                int orderInt = 0;
                if (order is double od)
                    orderInt = (int)od;

                int rank;
                if (orderInt == 0)
                {
                    // Descending: count values greater than target, add 1
                    rank = values.Count(v => v > targetValue) + 1;
                }
                else
                {
                    // Ascending: count values less than target, add 1
                    rank = values.Count(v => v < targetValue) + 1;
                }

                return (double)rank;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"COLORRANK error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
