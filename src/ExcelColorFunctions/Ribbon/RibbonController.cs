using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using ExcelColorFunctions.Functions;
using Microsoft.Office.Interop.Excel;
using Application = Microsoft.Office.Interop.Excel.Application;

namespace ExcelColorFunctions.Ribbon
{
    /// <summary>
    /// Controls the custom ribbon tab for Colour Functions.
    /// </summary>
    [ComVisible(true)]
    public class RibbonController : ExcelRibbon
    {
        /// <summary>
        /// Returns the Ribbon XML markup for the custom UI.
        /// </summary>
        /// <param name="ribbonID">The ribbon identifier.</param>
        /// <returns>The custom UI XML string.</returns>
        public override string GetCustomUI(string ribbonID)
        {
            return @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
  <ribbon>
    <tabs>
      <tab id='tabColorFunctions' label='Colour Functions'>
        <group id='grpTools' label='Tools'>
          <button id='btnRecalc'
                  label='Recalculate Colour Functions'
                  imageMso='Refresh'
                  size='large'
                  onAction='OnRecalcClick'
                  screentip='Force recalculate all colour functions'
                  supertip='Click after changing cell colours to update all SUMCOLOR, AVGCOLOR and related function results.' />
          <button id='btnAbout'
                  label='About'
                  imageMso='Info'
                  size='normal'
                  onAction='OnAboutClick' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        /// <summary>
        /// Handles the Recalculate button click. Invalidates cache and forces full recalculation.
        /// </summary>
        /// <param name="control">The ribbon control that was clicked.</param>
        public void OnRecalcClick(IRibbonControl control)
        {
            try
            {
                FunctionBase.Cache.InvalidateAll();
                var app = (Application)ExcelDnaUtil.Application;
                app.CalculateFull();
                app.StatusBar = "Colour functions recalculated.";

                Task.Delay(2000).ContinueWith(_ =>
                {
                    try
                    {
                        app.StatusBar = false;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"StatusBar reset error: {ex.Message}");
                    }
                });
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"OnRecalcClick error: {ex.Message}");
            }
        }

        /// <summary>
        /// Handles the About button click. Shows version and usage information.
        /// </summary>
        /// <param name="control">The ribbon control that was clicked.</param>
        public void OnAboutClick(IRibbonControl control)
        {
            try
            {
                MessageBox.Show(
                    "Excel Colour Functions Add-In\n" +
                    "Version 1.0.0\n\n" +
                    "Provides colour-based worksheet functions including:\n" +
                    "SUMCOLOR, AVGCOLOR, COUNTCOLOR, MINCOLOR, MAXCOLOR,\n" +
                    "MEDIANCOLOR, STDEVCOLOR, PRODUCTCOLOR, COLORRANK,\n" +
                    "SUMFONTCOLOR, AVGFONTCOLOR, COUNTFONTCOLOR,\n" +
                    "SUMCOLORIF, COUNTCOLORIF, LARGECOLOR, SMALLCOLOR,\n" +
                    "GETBGCOLOR, GETFONTCOLOR, ISCOLOR,\n" +
                    "SUMCOLORCF, COUNTCOLORCF\n\n" +
                    "Usage tip: Fill a reference cell with the colour you want\n" +
                    "to match, then pass it as the ref_cell argument.",
                    "About Colour Functions",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"OnAboutClick error: {ex.Message}");
            }
        }
    }
}
