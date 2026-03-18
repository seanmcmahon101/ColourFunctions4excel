using System;
using System.Diagnostics;
using ExcelDna.Integration;
using ExcelColorFunctions.Functions;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Events
{
    /// <summary>
    /// Handles Excel application events to invalidate the colour cache and trigger recalculation.
    /// </summary>
    public class RecalcEventHandler : IExcelAddIn
    {
        private Application _app;

        /// <summary>
        /// Called when the add-in is loaded. Subscribes to sheet change events.
        /// </summary>
        public void AutoOpen()
        {
            try
            {
                _app = (Application)ExcelDnaUtil.Application;
                _app.SheetChange += OnSheetChange;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"RecalcEventHandler.AutoOpen error: {ex.Message}");
            }
        }

        /// <summary>
        /// Called when the add-in is unloaded. Unsubscribes events and clears cache.
        /// </summary>
        public void AutoClose()
        {
            try
            {
                if (_app != null)
                {
                    _app.SheetChange -= OnSheetChange;
                    _app = null;
                }
                FunctionBase.Cache.InvalidateAll();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"RecalcEventHandler.AutoClose error: {ex.Message}");
            }
        }

        private void OnSheetChange(object sheet, Range target)
        {
            try
            {
                FunctionBase.Cache.InvalidateAll();
                _app.CalculateFull();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"OnSheetChange error: {ex.Message}");
            }
        }
    }
}
