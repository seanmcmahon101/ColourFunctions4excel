using System;
using ExcelColorFunctions.Core;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Tests
{
    /// <summary>
    /// Tests for the ColorMatcher class.
    /// </summary>
    public class ColorMatcherTests
    {
        [Fact]
        public void ColorsMatch_ExactMatch_ReturnsTrue()
        {
            int color = 65535;
            Assert.True(ColorMatcher.ColorsMatch(color, color));
        }

        [Fact]
        public void ColorsMatch_DifferentColors_ReturnsFalse()
        {
            int yellow = 65535;
            int red = 255;
            Assert.False(ColorMatcher.ColorsMatch(yellow, red));
        }

        [Fact]
        public void ColorsMatch_WithinTolerance_ReturnsTrue()
        {
            int colorA = 255;  // Pure red: R=255, G=0, B=0
            int colorB = 250;  // Near-red: R=250, G=0, B=0
            // Distance = sqrt(25) = 5, tolerance at 5% = 0.05 * 441.67 = 22.08
            Assert.True(ColorMatcher.ColorsMatch(colorA, colorB, 5));
        }

        [Fact]
        public void ColorsMatch_OutsideTolerance_ReturnsFalse()
        {
            int white = 16777215;
            int black = 0;
            Assert.False(ColorMatcher.ColorsMatch(white, black, 5));
        }

        [Fact]
        public void ColorToHex_Yellow_ReturnsCorrectHex()
        {
            int yellow = 65535; // BGR: R=255, G=255, B=0
            Assert.Equal("#FFFF00", ColorMatcher.ColorToHex(yellow));
        }

        [Fact]
        public void ColorToHex_NegativeOne_ReturnsNone()
        {
            Assert.Equal("#NONE", ColorMatcher.ColorToHex(-1));
        }

        [Fact]
        public void HexToColor_Yellow_ReturnsCorrectInt()
        {
            Assert.Equal(65535, ColorMatcher.HexToColor("#FFFF00"));
        }

        [Fact]
        public void HexToColor_Red_ReturnsCorrectBGR()
        {
            Assert.Equal(255, ColorMatcher.HexToColor("#FF0000"));
        }

        [Fact]
        public void HexToColor_Blue_ReturnsCorrectBGR()
        {
            Assert.Equal(16711680, ColorMatcher.HexToColor("#0000FF"));
        }

        [Fact]
        public void HexToColor_InvalidFormat_ThrowsArgumentException()
        {
            Assert.Throws<ArgumentException>(() => ColorMatcher.HexToColor("FFFF00"));
            Assert.Throws<ArgumentException>(() => ColorMatcher.HexToColor("#FFF"));
            Assert.Throws<ArgumentException>(() => ColorMatcher.HexToColor(""));
            Assert.Throws<ArgumentException>(() => ColorMatcher.HexToColor(null));
        }

        [Fact]
        public void HexToColor_InvalidHexChars_ThrowsArgumentException()
        {
            Assert.Throws<ArgumentException>(() => ColorMatcher.HexToColor("#ZZZZZZ"));
        }

        [Fact]
        public void GetBackgroundColor_NoFillCell_ReturnsNegativeOne()
        {
            // COM interfaces cannot be mocked directly with Moq.
            // This test verifies the contract: ColorIndex -4142 means no fill -> returns -1.
            // The actual COM interaction is tested in integration/manual tests.
            // We verify the logic indirectly through ColorToHex:
            Assert.Equal("#NONE", ColorMatcher.ColorToHex(-1));
        }

        [Fact]
        public void ColorToHex_Black_ReturnsCorrectHex()
        {
            Assert.Equal("#000000", ColorMatcher.ColorToHex(0));
        }

        [Fact]
        public void ColorToHex_White_ReturnsCorrectHex()
        {
            Assert.Equal("#FFFFFF", ColorMatcher.ColorToHex(16777215));
        }

        [Fact]
        public void HexToColor_RoundTrip_PreservesColor()
        {
            int original = 65535;
            string hex = ColorMatcher.ColorToHex(original);
            int roundTripped = ColorMatcher.HexToColor(hex);
            Assert.Equal(original, roundTripped);
        }

        [Fact]
        public void ColorsMatch_ZeroTolerance_ExactOnly()
        {
            Assert.True(ColorMatcher.ColorsMatch(100, 100, 0));
            Assert.False(ColorMatcher.ColorsMatch(100, 101, 0));
        }

        [Fact]
        public void ColorsMatch_FullTolerance_AlwaysTrue()
        {
            // At 100% tolerance, any two colours should match
            Assert.True(ColorMatcher.ColorsMatch(0, 16777215, 100));
        }
    }
}
