using System;
using System.Diagnostics;
using ExcelDna.Integration;

namespace ExcelColorFunctions.Functions.Core
{
    /// <summary>
    /// Provides SUMCOLOR, SUMFONTCOLOR, and SUMCOLORIF worksheet functions.
    /// </summary>
    public static class SumColorFunctions
    {
        /// <summary>
        /// Sums cells in range whose background colour matches the reference cell.
        /// </summary>
        /// <param name="range">Range to sum.</param>
        /// <param name="refCell">A cell whose background colour is used as the match colour.</param>
        /// <returns>Sum of matching numeric values, or an Excel error.</returns>
        [ExcelFunction(
            Name = "SUMCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Sums cells in range whose background colour matches the reference cell.")]
        public static object SUMCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to sum", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = "A cell whose background colour is used as the match colour.", AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double[] values = FunctionBase.ResolveAndMatch(range, refCell, false);
                if (values == null)
                    return ExcelError.ExcelErrorRef;

                double sum = 0;
                foreach (double v in values)
                    sum += v;
                return sum;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SUMCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Sums cells whose font colour matches the reference cell.
        /// </summary>
        /// <param name="range">Range to sum.</param>
        /// <param name="refCell">A cell whose font colour is used as the match colour.</param>
        /// <returns>Sum of matching numeric values, or an Excel error.</returns>
        [ExcelFunction(
            Name = "SUMFONTCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Sums cells whose font colour matches the reference cell.")]
        public static object SUMFONTCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to sum", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = "A cell whose font colour is used as the match colour.", AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double[] values = FunctionBase.ResolveAndMatch(range, refCell, true);
                if (values == null)
                    return ExcelError.ExcelErrorRef;

                double sum = 0;
                foreach (double v in values)
                    sum += v;
                return sum;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SUMFONTCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Sums colour-matched cells that also meet a criteria.
        /// </summary>
        /// <param name="range">Range to sum.</param>
        /// <param name="refCell">A cell whose background colour is used as the match colour.</param>
        /// <param name="criteriaRange">Range to evaluate criteria against (must match range dimensions).</param>
        /// <param name="criteria">Criteria expression (number, text, wildcard, or comparison string).</param>
        /// <returns>Sum of matching and criteria-met numeric values, or an Excel error.</returns>
        [ExcelFunction(
            Name = "SUMCOLORIF",
            Category = FunctionBase.CATEGORY,
            Description = "Sums colour-matched cells that also meet a criteria.")]
        public static object SUMCOLORIF(
            [ExcelArgument(Name = "range", Description = "Range to sum", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = "A cell whose background colour is used as the match colour.", AllowReference = true)] object refCell,
            [ExcelArgument(Name = "criteria_range", Description = "Range to evaluate criteria against", AllowReference = true)] object criteriaRange,
            [ExcelArgument(Name = "criteria", Description = "Criteria expression", AllowReference = true)] object criteria)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                double[] values = FunctionBase.ResolveMatchAndFilter(range, refCell, criteriaRange, criteria);
                if (values == null)
                    return ExcelError.ExcelErrorRef;
                if (values.Length == 0)
                    return ExcelError.ExcelErrorValue;

                double sum = 0;
                foreach (double v in values)
                    sum += v;
                return sum;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SUMCOLORIF error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
