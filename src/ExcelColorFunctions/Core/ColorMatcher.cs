using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Core
{
    /// <summary>
    /// Central engine for colour matching and conversion operations.
    /// </summary>
    public static class ColorMatcher
    {
        /// <summary>
        /// Gets the background colour of a cell as an integer.
        /// </summary>
        /// <param name="cell">The Excel range cell to inspect.</param>
        /// <returns>The BGR colour integer, or -1 if no fill.</returns>
        public static int GetBackgroundColor(Range cell)
        {
            try
            {
                if (cell.Interior.ColorIndex != null && (int)cell.Interior.ColorIndex == -4142)
                    return -1;
                return (int)(double)cell.Interior.Color;
            }
            catch (COMException ex)
            {
                Debug.WriteLine($"GetBackgroundColor COM error: {ex.Message}");
                return -1;
            }
        }

        /// <summary>
        /// Gets the font colour of a cell as an integer.
        /// </summary>
        /// <param name="cell">The Excel range cell to inspect.</param>
        /// <returns>The BGR colour integer.</returns>
        public static int GetFontColor(Range cell)
        {
            try
            {
                return (int)(double)cell.Font.Color;
            }
            catch (COMException ex)
            {
                Debug.WriteLine($"GetFontColor COM error: {ex.Message}");
                return 0;
            }
        }

        /// <summary>
        /// Determines whether two BGR colour integers match within an optional tolerance.
        /// </summary>
        /// <param name="colorA">First BGR colour integer.</param>
        /// <param name="colorB">Second BGR colour integer.</param>
        /// <param name="tolerancePct">Tolerance percentage (0 = exact match).</param>
        /// <returns>True if colours match within tolerance.</returns>
        public static bool ColorsMatch(int colorA, int colorB, int tolerancePct = 0)
        {
            if (tolerancePct == 0)
                return colorA == colorB;

            int rA = colorA & 0xFF;
            int gA = (colorA >> 8) & 0xFF;
            int bA = (colorA >> 16) & 0xFF;

            int rB = colorB & 0xFF;
            int gB = (colorB >> 8) & 0xFF;
            int bB = (colorB >> 16) & 0xFF;

            double distance = Math.Sqrt(
                Math.Pow(rA - rB, 2) +
                Math.Pow(gA - gB, 2) +
                Math.Pow(bA - bB, 2));

            const double maxDistance = 441.6729559300637;
            double toleranceDistance = (tolerancePct / 100.0) * maxDistance;

            return distance <= toleranceDistance;
        }

        /// <summary>
        /// Converts an Excel BGR colour integer to an HTML hex string.
        /// </summary>
        /// <param name="color">The BGR colour integer.</param>
        /// <returns>HTML hex string e.g. "#FFFF00", or "#NONE" if colour is -1.</returns>
        public static string ColorToHex(int color)
        {
            if (color == -1)
                return "#NONE";

            int r = color & 0xFF;
            int g = (color >> 8) & 0xFF;
            int b = (color >> 16) & 0xFF;

            return $"#{r:X2}{g:X2}{b:X2}";
        }

        /// <summary>
        /// Parses an HTML hex colour string to an Excel BGR integer.
        /// </summary>
        /// <param name="hex">HTML hex string in "#RRGGBB" format.</param>
        /// <returns>Excel BGR colour integer.</returns>
        /// <exception cref="ArgumentException">Thrown if format is invalid.</exception>
        public static int HexToColor(string hex)
        {
            if (string.IsNullOrEmpty(hex) || hex.Length != 7 || hex[0] != '#')
                throw new ArgumentException($"Invalid hex colour format: '{hex}'. Expected '#RRGGBB'.");

            try
            {
                int r = Convert.ToInt32(hex.Substring(1, 2), 16);
                int g = Convert.ToInt32(hex.Substring(3, 2), 16);
                int b = Convert.ToInt32(hex.Substring(5, 2), 16);

                return r | (g << 8) | (b << 16);
            }
            catch (FormatException)
            {
                throw new ArgumentException($"Invalid hex colour format: '{hex}'. Expected '#RRGGBB'.");
            }
        }
    }
}
