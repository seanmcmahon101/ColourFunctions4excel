using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;

namespace ExcelColorFunctions.Core
{
    /// <summary>
    /// Thread-safe cache for background and font colour lookups per recalculation cycle.
    /// </summary>
    public class ColorCache
    {
        private readonly Dictionary<string, int> _bgCache = new Dictionary<string, int>();
        private readonly Dictionary<string, int> _fontCache = new Dictionary<string, int>();
        private readonly object _lock = new object();

        /// <summary>
        /// Clears both background and font colour caches.
        /// </summary>
        public void InvalidateAll()
        {
            lock (_lock)
            {
                _bgCache.Clear();
                _fontCache.Clear();
            }
        }

        /// <summary>
        /// Gets the cached background colour for a cell, or reads and caches it.
        /// </summary>
        /// <param name="cell">The Excel range cell.</param>
        /// <returns>The BGR colour integer.</returns>
        public int GetBg(Range cell)
        {
            string key = GetCacheKey(cell);
            lock (_lock)
            {
                if (_bgCache.TryGetValue(key, out int cached))
                    return cached;
            }

            int color = ColorMatcher.GetBackgroundColor(cell);

            lock (_lock)
            {
                _bgCache[key] = color;
            }

            return color;
        }

        /// <summary>
        /// Gets the cached font colour for a cell, or reads and caches it.
        /// </summary>
        /// <param name="cell">The Excel range cell.</param>
        /// <returns>The BGR colour integer.</returns>
        public int GetFont(Range cell)
        {
            string key = GetCacheKey(cell);
            lock (_lock)
            {
                if (_fontCache.TryGetValue(key, out int cached))
                    return cached;
            }

            int color = ColorMatcher.GetFontColor(cell);

            lock (_lock)
            {
                _fontCache[key] = color;
            }

            return color;
        }

        private static string GetCacheKey(Range cell)
        {
            try
            {
                return $"{cell.Worksheet.Name}!{cell.Address}";
            }
            catch (COMException ex)
            {
                Debug.WriteLine($"GetCacheKey COM error: {ex.Message}");
                return cell.Address ?? "Unknown";
            }
        }
    }
}
