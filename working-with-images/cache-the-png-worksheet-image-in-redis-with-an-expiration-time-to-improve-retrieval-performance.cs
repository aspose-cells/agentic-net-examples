using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsRedisCache
{
    /// <summary>
    /// Simple in‑memory cache that mimics basic Redis string operations with expiration.
    /// </summary>
    internal static class SimpleRedisCache
    {
        private static readonly Dictionary<string, CacheItem> _store = new();

        private class CacheItem
        {
            public byte[] Data { get; set; }
            public DateTime Expiration { get; set; }
        }

        /// <summary>
        /// Stores a value with an expiration time.
        /// </summary>
        public static bool StringSet(string key, byte[] value, TimeSpan expiration)
        {
            lock (_store)
            {
                _store[key] = new CacheItem
                {
                    Data = value,
                    Expiration = DateTime.UtcNow.Add(expiration)
                };
            }
            return true;
        }

        /// <summary>
        /// Retrieves a value; returns null if missing or expired.
        /// </summary>
        public static byte[] StringGet(string key)
        {
            lock (_store)
            {
                if (_store.TryGetValue(key, out var item))
                {
                    if (DateTime.UtcNow <= item.Expiration)
                    {
                        return item.Data;
                    }
                    // Expired – remove entry
                    _store.Remove(key);
                }
            }
            return null;
        }
    }

    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        ///   1. Path to the source Excel workbook (e.g., "sample.xlsx")
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: AsposeCellsRedisCache <excelFilePath>");
                return;
            }

            string excelPath = args[0];
            const string cacheKey = "worksheet:page:0:png";
            TimeSpan cacheExpiration = TimeSpan.FromMinutes(10); // adjust as needed

            try
            {
                // Validate Excel file existence
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                    return;
                }

                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0]; // first worksheet

                // Prepare rendering options for PNG
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 150,
                    VerticalResolution = 150
                };

                // Render first page to a memory stream
                using (MemoryStream imageStream = new MemoryStream())
                {
                    SheetRender renderer = new SheetRender(sheet, renderOptions);
                    if (renderer.PageCount == 0)
                    {
                        Console.WriteLine("Error: No pages were generated for the worksheet.");
                        return;
                    }

                    // Render page 0 (first page) directly to the stream
                    renderer.ToImage(0, imageStream);
                    byte[] pngBytes = imageStream.ToArray();

                    // Store PNG bytes in the simple cache with expiration
                    bool setResult = SimpleRedisCache.StringSet(cacheKey, pngBytes, cacheExpiration);
                    if (!setResult)
                    {
                        Console.WriteLine("Error: Failed to store image in cache.");
                        return;
                    }

                    Console.WriteLine($"Image cached under key '{cacheKey}' for {cacheExpiration.TotalMinutes} minutes.");

                    // Demonstrate retrieval from cache
                    byte[] retrievedBytes = SimpleRedisCache.StringGet(cacheKey);
                    if (retrievedBytes == null)
                    {
                        Console.WriteLine("Error: Cached image could not be retrieved (may have expired).");
                        return;
                    }

                    string outputPath = "cached_page0.png";
                    File.WriteAllBytes(outputPath, retrievedBytes);
                    Console.WriteLine($"Cached image retrieved and saved to '{outputPath}'.");
                }
            }
            catch (IOException ioe)
            {
                Console.WriteLine($"IO error: {ioe.Message}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.GetType().Name} - {ex.Message}");
            }
        }
    }
}