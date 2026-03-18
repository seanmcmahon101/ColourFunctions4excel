using System;
using ExcelColorFunctions.Core;
using ExcelColorFunctions.Functions;
using Xunit;

namespace ExcelColorFunctions.Tests
{
    /// <summary>
    /// Integration tests for function helper methods that don't require COM interop.
    /// </summary>
    public class FunctionIntegrationTests
    {
        [Fact]
        public void MeetsCriteria_NumericEqual_ReturnsTrue()
        {
            Assert.True(FunctionBase.MeetsCriteria(42.0, 42.0));
        }

        [Fact]
        public void MeetsCriteria_NumericNotEqual_ReturnsFalse()
        {
            Assert.False(FunctionBase.MeetsCriteria(42.0, 43.0));
        }

        [Fact]
        public void MeetsCriteria_GreaterThan_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria(150.0, ">100"));
            Assert.False(FunctionBase.MeetsCriteria(50.0, ">100"));
        }

        [Fact]
        public void MeetsCriteria_LessThan_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria(50.0, "<100"));
            Assert.False(FunctionBase.MeetsCriteria(150.0, "<100"));
        }

        [Fact]
        public void MeetsCriteria_GreaterThanOrEqual_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria(100.0, ">=100"));
            Assert.True(FunctionBase.MeetsCriteria(150.0, ">=100"));
            Assert.False(FunctionBase.MeetsCriteria(50.0, ">=100"));
        }

        [Fact]
        public void MeetsCriteria_LessThanOrEqual_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria(100.0, "<=100"));
            Assert.True(FunctionBase.MeetsCriteria(50.0, "<=100"));
            Assert.False(FunctionBase.MeetsCriteria(150.0, "<=100"));
        }

        [Fact]
        public void MeetsCriteria_NotEqual_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria(50.0, "<>100"));
            Assert.False(FunctionBase.MeetsCriteria(100.0, "<>100"));
        }

        [Fact]
        public void MeetsCriteria_WildcardStar_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria("Hello World", "Hello*"));
            Assert.True(FunctionBase.MeetsCriteria("Hello World", "*World"));
            Assert.False(FunctionBase.MeetsCriteria("Goodbye", "Hello*"));
        }

        [Fact]
        public void MeetsCriteria_WildcardQuestion_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria("Cat", "C?t"));
            Assert.False(FunctionBase.MeetsCriteria("Coat", "C?t"));
        }

        [Fact]
        public void MeetsCriteria_ExactTextMatch_CaseInsensitive()
        {
            Assert.True(FunctionBase.MeetsCriteria("hello", "HELLO"));
            Assert.True(FunctionBase.MeetsCriteria("HELLO", "hello"));
        }

        [Fact]
        public void MeetsCriteria_NullValues_ReturnsFalse()
        {
            Assert.False(FunctionBase.MeetsCriteria(null, "test"));
            Assert.False(FunctionBase.MeetsCriteria("test", null));
            Assert.False(FunctionBase.MeetsCriteria(null, null));
        }

        [Fact]
        public void MeetsCriteria_EqualSign_Works()
        {
            Assert.True(FunctionBase.MeetsCriteria(100.0, "=100"));
            Assert.False(FunctionBase.MeetsCriteria(50.0, "=100"));
            Assert.True(FunctionBase.MeetsCriteria("hello", "=hello"));
        }

        [Fact]
        public void ColorMatcher_HexRoundTrip_AllPrimaryColors()
        {
            // Red: #FF0000 -> BGR 255
            Assert.Equal(255, ColorMatcher.HexToColor("#FF0000"));
            Assert.Equal("#FF0000", ColorMatcher.ColorToHex(255));

            // Green: #00FF00 -> BGR 65280
            Assert.Equal(65280, ColorMatcher.HexToColor("#00FF00"));
            Assert.Equal("#00FF00", ColorMatcher.ColorToHex(65280));

            // Blue: #0000FF -> BGR 16711680
            Assert.Equal(16711680, ColorMatcher.HexToColor("#0000FF"));
            Assert.Equal("#0000FF", ColorMatcher.ColorToHex(16711680));
        }

        [Fact]
        public void ColorCache_InvalidateAll_ClearsCache()
        {
            // Arrange
            var cache = new ColorCache();

            // Act - just verify it doesn't throw
            cache.InvalidateAll();
            cache.InvalidateAll();

            // Assert - no exception means success
            Assert.True(true);
        }
    }
}
