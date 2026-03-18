using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Core
{
    /// <summary>
    /// Resolves the visually displayed colour of a cell, accounting for conditional formatting.
    /// </summary>
    public static class ConditionalFormatResolver
    {
        /// <summary>
        /// Gets the effective background colour of a cell after evaluating conditional formatting rules.
        /// </summary>
        /// <param name="cell">The Excel range cell.</param>
        /// <param name="app">The Excel Application instance.</param>
        /// <returns>The BGR colour integer of the visually displayed background.</returns>
        public static int GetEvaluatedBackgroundColor(Range cell, Application app)
        {
            try
            {
                FormatConditions conditions = cell.FormatConditions;
                for (int i = 1; i <= conditions.Count; i++)
                {
                    try
                    {
                        object condObj = conditions[i];
                        if (condObj is FormatCondition fc)
                        {
                            if (fc.Type == (int)XlFormatConditionType.xlCellValue ||
                                fc.Type == (int)XlFormatConditionType.xlExpression)
                            {
                                if (EvaluateCondition(cell, fc, app))
                                {
                                    try
                                    {
                                        int cfColor = (int)(double)fc.Interior.Color;
                                        Marshal.ReleaseComObject(fc);
                                        return cfColor;
                                    }
                                    catch (COMException)
                                    {
                                        Marshal.ReleaseComObject(fc);
                                    }
                                }
                                else
                                {
                                    Marshal.ReleaseComObject(fc);
                                }
                            }
                        }
                    }
                    catch (COMException ex)
                    {
                        Debug.WriteLine($"CF evaluation error at index {i}: {ex.Message}");
                    }
                }
            }
            catch (COMException ex)
            {
                Debug.WriteLine($"GetEvaluatedBackgroundColor COM error: {ex.Message}");
            }

            return ColorMatcher.GetBackgroundColor(cell);
        }

        /// <summary>
        /// Evaluates whether a conditional formatting rule is met for a given cell.
        /// </summary>
        /// <param name="cell">The Excel range cell.</param>
        /// <param name="fc">The format condition to evaluate.</param>
        /// <param name="app">The Excel Application instance.</param>
        /// <returns>True if the condition is met.</returns>
        public static bool EvaluateCondition(Range cell, FormatCondition fc, Application app)
        {
            try
            {
                if (fc.Type == (int)XlFormatConditionType.xlExpression)
                {
                    object result = app.Evaluate(fc.Formula1);
                    if (result is bool bResult)
                        return bResult;
                    if (result is double dResult)
                        return dResult != 0;
                    return false;
                }

                if (fc.Type == (int)XlFormatConditionType.xlCellValue)
                {
                    object cellVal = cell.Value2;
                    if (cellVal == null)
                        return false;

                    double cellDouble;
                    if (cellVal is double d)
                        cellDouble = d;
                    else if (!double.TryParse(cellVal.ToString(), out cellDouble))
                        return false;

                    object formula1Result = app.Evaluate(fc.Formula1);
                    double val1 = Convert.ToDouble(formula1Result);

                    int op = fc.Operator;

                    switch (op)
                    {
                        case (int)XlFormatConditionOperator.xlEqual:
                            return cellDouble == val1;
                        case (int)XlFormatConditionOperator.xlNotEqual:
                            return cellDouble != val1;
                        case (int)XlFormatConditionOperator.xlGreater:
                            return cellDouble > val1;
                        case (int)XlFormatConditionOperator.xlGreaterEqual:
                            return cellDouble >= val1;
                        case (int)XlFormatConditionOperator.xlLess:
                            return cellDouble < val1;
                        case (int)XlFormatConditionOperator.xlLessEqual:
                            return cellDouble <= val1;
                        case (int)XlFormatConditionOperator.xlBetween:
                        {
                            object formula2Result = app.Evaluate(fc.Formula2);
                            double val2 = Convert.ToDouble(formula2Result);
                            return cellDouble >= Math.Min(val1, val2) && cellDouble <= Math.Max(val1, val2);
                        }
                        case (int)XlFormatConditionOperator.xlNotBetween:
                        {
                            object formula2Result = app.Evaluate(fc.Formula2);
                            double val2 = Convert.ToDouble(formula2Result);
                            return cellDouble < Math.Min(val1, val2) || cellDouble > Math.Max(val1, val2);
                        }
                        default:
                            return false;
                    }
                }
            }
            catch (COMException ex)
            {
                Debug.WriteLine($"EvaluateCondition COM error: {ex.Message}");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"EvaluateCondition error: {ex.Message}");
            }

            return false;
        }
    }
}
