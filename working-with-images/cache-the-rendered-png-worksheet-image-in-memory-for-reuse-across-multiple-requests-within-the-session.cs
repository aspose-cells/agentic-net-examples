using System;
using System.Collections.Concurrent;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsImageCacheDemo
{
    class Program
    {
        // Simple thread‑safe in‑memory cache for the application lifetime
        private static readonly ConcurrentDictionary<string, byte[]> ImageCache = new ConcurrentDictionary<string, byte[]>();

        /// <summary>
        /// Returns a PNG image of a worksheet page. The image is cached in memory for the duration of the session.
        /// </summary>
        /// <param name="excelFilePath">Full path to the Excel file.</param>
        /// <param name="sheetIndex">Zero‑based index of the worksheet.</param>
        /// <param name="pageIndex">Zero‑based page index (as calculated by SheetRender).</param>
        /// <returns>Byte array containing PNG data.</returns>
        private static byte[] GetWorksheetPagePng(string excelFilePath, int sheetIndex, int pageIndex)
        {
            if (string.IsNullOrEmpty(excelFilePath))
                throw new ArgumentException("Excel file path must be provided.", nameof(excelFilePath));

            if (!File.Exists(excelFilePath))
                throw new FileNotFoundException("Excel file not found.", excelFilePath);

            // Build a unique cache key based on file path, last write time, sheet index and page index.
            var fileInfo = new FileInfo(excelFilePath);
            string cacheKey = $"{excelFilePath}|{fileInfo.LastWriteTimeUtc.Ticks}|{sheetIndex}|{pageIndex}";

            // Try to get the image from cache.
            if (ImageCache.TryGetValue(cacheKey, out byte[] cachedBytes))
            {
                Console.WriteLine("Cache hit – returning image from memory.");
                return cachedBytes;
            }

            Console.WriteLine("Cache miss – rendering image.");

            Workbook workbook;
            try
            {
                // Load workbook (only the required sheet will be accessed later).
                workbook = new Workbook(excelFilePath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to load workbook: {ex.Message}", ex);
            }

            if (sheetIndex < 0 || sheetIndex >= workbook.Worksheets.Count)
                throw new ArgumentOutOfRangeException(nameof(sheetIndex), "Sheet index is out of range.");

            Worksheet sheet = workbook.Worksheets[sheetIndex];

            // Configure rendering options for PNG.
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                // In recent Aspose.Cells versions the ImageType enum may be unavailable; use SaveFormat instead.
                SaveFormat = SaveFormat.Png,
                OnePagePerSheet = false, // allow multi‑page rendering
                HorizontalResolution = 150,
                VerticalResolution = 150
            };

            // Create the renderer.
            SheetRender renderer = new SheetRender(sheet, options);

            if (pageIndex < 0 || pageIndex >= renderer.PageCount)
                throw new ArgumentOutOfRangeException(nameof(pageIndex), "Page index is out of range for the selected worksheet.");

            // Render the requested page to a memory stream.
            using (MemoryStream ms = new MemoryStream())
            {
                try
                {
                    renderer.ToImage(pageIndex, ms);
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException($"Failed to render page {pageIndex}: {ex.Message}", ex);
                }

                byte[] pngBytes = ms.ToArray();

                // Store the rendered image in the cache.
                ImageCache[cacheKey] = pngBytes;

                return pngBytes;
            }
        }

        /// <summary>
        /// Simulates handling a request that needs the PNG image of a worksheet page.
        /// </summary>
        /// <param name="requestId">Identifier for the simulated request (for logging).</param>
        /// <param name="excelFilePath">Path to the Excel file.</param>
        /// <param name="sheetIndex">Worksheet index.</param>
        /// <param name="pageIndex">Page index.</param>
        private static void HandleRequest(string requestId, string excelFilePath, int sheetIndex, int pageIndex)
        {
            try
            {
                Console.WriteLine($"--- Request {requestId} started ---");
                byte[] pngData = GetWorksheetPagePng(excelFilePath, sheetIndex, pageIndex);

                // For demonstration, write the image to a temporary file named with the request id.
                string outputPath = Path.Combine(Path.GetTempPath(), $"Worksheet_{requestId}.png");
                File.WriteAllBytes(outputPath, pngData);
                Console.WriteLine($"Image for request {requestId} saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in request {requestId}: {ex.Message}");
            }
            finally
            {
                Console.WriteLine($"--- Request {requestId} finished ---\n");
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // Ensure Aspose.Cells license is applied if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Path to a sample Excel file. Adjust the path to point to a real file on your machine.
                string excelPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SampleData.xlsx");

                // Create a simple workbook file if it does not exist (so the demo can run out‑of‑the‑box).
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine("Sample Excel file not found – creating a temporary workbook.");
                    Workbook wb = new Workbook();
                    Worksheet ws = wb.Worksheets[0];
                    ws.Name = "DemoSheet";

                    // Populate some data to generate multiple pages when printed.
                    for (int row = 0; row < 200; row++)
                    {
                        for (int col = 0; col < 10; col++)
                        {
                            ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    // Set a page setup that forces pagination (e.g., fit to 1 page wide, many pages tall).
                    ws.PageSetup.SetFitToPages(1, 0);
                    ws.PageSetup.PrintArea = "A1:J200";

                    wb.Save(excelPath);
                    Console.WriteLine($"Created temporary workbook at: {excelPath}");
                }

                // Simulate two separate requests that need the same worksheet page.
                // The first call will render and cache; the second will retrieve from cache.
                HandleRequest("A1", excelPath, sheetIndex: 0, pageIndex: 0);
                HandleRequest("A2", excelPath, sheetIndex: 0, pageIndex: 0);

                // Demonstrate accessing a different page (still cached independently).
                HandleRequest("B1", excelPath, sheetIndex: 0, pageIndex: 1);

                Console.WriteLine("Demo completed. Press any key to exit.");
                Console.ReadKey();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}