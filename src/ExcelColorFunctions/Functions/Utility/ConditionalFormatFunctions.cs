using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelColorFunctions.Core;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Functions.Utility
{
    /// <summary>
    /// Provides SUMCOLORCF and COUNTCOLORCF worksheet functions that account for conditional formatting.
    /// </summary>
    public static class ConditionalFormatFunctions
    {
        /// <summary>
        /// Sums cells whose visually displayed background colour (including conditional formatting) matches the reference cell.
        /// </summary>
        [ExcelFunction(
            Name = "SUMCOLORCF",
            Category = FunctionBase.CATEGORY,
            Description = "Sums cells using evaluated conditional format colour matching.")]
        public static object SUMCOLORCF(
            [ExcelArgument(Name = "range", Description = "Range to sum", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                var app = (Application)ExcelDnaUtil.Application;
                int refColor = FunctionBase.ResolveRefColor(refCell, false);
                if (refColor == int.MinValue)
                    return ExcelError.ExcelErrorRef;

                Range excelRange = FunctionBase.ResolveRange(range);
                if (excelRange == null)
                    return ExcelError.ExcelErrorRef;

                double sum = 0;
                try
                {
                    foreach (Range cell in RangeHelper.IterateCells(excelRange))
                    {
                        try
                        {
                            int cellColor = ConditionalFormatResolver.GetEvaluatedBackgroundColor(cell, app);
                            if (ColorMatcher.ColorsMatch(cellColor, refColor))
                            {
                                double? val = RangeHelper.GetNumericValue(cell);
                                if (val.HasValue)
                                    sum += val.Value;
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

                return sum;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"SUMCOLORCF error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }

        /// <summary>
        /// Counts cells whose visually displayed background colour (including conditional formatting) matches the reference cell.
        /// </summary>
        [ExcelFunction(
            Name = "COUNTCOLORCF",
            Category = FunctionBase.CATEGORY,
            Description = "Counts cells using evaluated conditional format colour matching.")]
        public static object COUNTCOLORCF(
            [ExcelArgument(Name = "range", Description = "Range to count", AllowReference = true)] object range,
            [ExcelArgument(Name = "ref_cell", Description = FunctionBase.REF_CELL_HELP, AllowReference = true)] object refCell)
        {
            try
            {
                if (refCell is ExcelError)
                    return ExcelError.ExcelErrorRef;

                var app = (Application)ExcelDnaUtil.Application;
                int refColor = FunctionBase.ResolveRefColor(refCell, false);
                if (refColor == int.MinValue)
                    return ExcelError.ExcelErrorRef;

                Range excelRange = FunctionBase.ResolveRange(range);
                if (excelRange == null)
                    return ExcelError.ExcelErrorRef;

                int count = 0;
                try
                {
                    foreach (Range cell in RangeHelper.IterateCells(excelRange))
                    {
                        try
                        {
                            int cellColor = ConditionalFormatResolver.GetEvaluatedBackgroundColor(cell, app);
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

                return (double)count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"COUNTCOLORCF error: {ex.Message}");
                return ExcelError.ExcelErrorNA;
            }
        }
    }
}
