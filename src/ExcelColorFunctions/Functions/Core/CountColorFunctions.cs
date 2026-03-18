using System;
using System.Diagnostics;
using ExcelDna.Integration;

namespace ExcelColorFunctions.Functions.Core
{
    /// <summary>
    /// Provides COUNTCOLOR, COUNTFONTCOLOR, and COUNTCOLORIF worksheet functions.
    /// </summary>
    public static class CountColorFunctions
    {
        /// <summary>
        /// Counts cells whose background colour matches the reference cell (including non-numeric).
        /// </summary>
        /// <param name="range">Range to count.</param>
        /// <param name="refCell">A cell whose background colour is used as the match colour.</param>
        /// <returns>Count of matching cells.</returns>
        [ExcelFunction(
            Name = "COUNTCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Counts cells whose background colour matches the reference cell.")]
        public static object COUNTCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to count", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                int count = FunctionBase.ResolveAndCount(range, refCell, false);
                if (count < 0)
                    return ExcelError.ExcelErrorRef;
                return (double)count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"COUNTCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Counts cells whose font colour matches the reference cell.
        /// </summary>
        /// <param name="range">Range to count.</param>
        /// <param name="refCell">A cell whose font colour is used as the match colour.</param>
        /// <returns>Count of matching cells.</returns>
        [ExcelFunction(
            Name = "COUNTFONTCOLOR",
            Category = FunctionBase.CATEGORY,
            Description = "Counts cells whose font colour matches the reference cell.")]
        public static object COUNTFONTCOLOR(
            [ExcelArgument(Name = "range", Description = "Range to count", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                int count = FunctionBase.ResolveAndCount(range, refCell, true);
                if (count < 0)
                    return ExcelError.ExcelErrorRef;
                return (double)count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"COUNTFONTCOLOR error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Counts colour-matched cells that also meet a criteria.
        /// </summary>
        /// <param name="range">Range to count.</param>
        /// <param name="refCell">A cell whose background colour is used as the match colour.</param>
        /// <param name="criteriaRange">Range to evaluate criteria against.</param>
        /// <param name="criteria">Criteria expression.</param>
        /// <returns>Count of matching cells that meet criteria.</returns>
        [ExcelFunction(
            Name = "COUNTCOLORIF",
            Category = FunctionBase.CATEGORY,
            Description = "Counts colour-matched cells that also meet a criteria.")]
        public static object COUNTCOLORIF(
            [ExcelArgument(Name = "range", Description = "Range to count", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell,
            [ExcelArgument(Name = "criteria_range", Description = "Range to evaluate criteria against", AllowReference = true)] object criteriaRange,
            [ExcelArgument(Name = "criteria", Description = "Criteria expression", AllowReference = true)] object criteria)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                int count = FunctionBase.ResolveCountAndFilter(range, refCell, criteriaRange, criteria);
                if (count == -1)
                    return ExcelError.ExcelErrorRef;
                if (count == -2)
                    return ExcelError.ExcelErrorValue;
                return (double)count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"COUNTCOLORIF error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
