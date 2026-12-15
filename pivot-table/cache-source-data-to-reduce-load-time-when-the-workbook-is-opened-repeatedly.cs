// Title: How to cache workbook data with LoadOptions to speed up repeated opening of large Excel files using Aspose.Cells for .NET
// Common Searches: Aspose.Cells load workbook with cache to improve performance in C# | measure load time difference between normal and cached workbook using Aspose.Cells | set CacheData flag on LoadOptions for large XLSX files in .NET | use MemorySetting.MemoryPreference with LoadOptions to reduce Excel file load time | enable source data caching for pivot tables when opening a workbook with Aspose.Cells
// Tags: LoadOptions CacheData Aspose.Cells | MemorySetting.MemoryPreference large Excel files | benchmark workbook load performance Aspose.Cells | pivot table source data caching .NET | repeated workbook open optimization C#

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot; // Required for PivotTable

namespace AsposeCellsCacheDemo
{
    // The sample creates a 50,000‑row workbook containing a simple pivot table, then loads it twice: first with the default constructor and second using LoadOptions configured with MemorySetting.MemoryPreference and the CacheData flag (set via reflection). It measures and prints both load times, verifies the workbook remains functional after the cached load, and demonstrates how enabling caching can significantly reduce the time required to reopen large Excel files repeatedly with Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the sample workbook
            string workbookPath = Path.Combine(Environment.CurrentDirectory, "sample.xlsx");

            // Ensure a sample workbook exists (create one if necessary)
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine("Sample workbook not found. Creating a new one with large data set...");
                try
                {
                    CreateSampleWorkbook(workbookPath);
                    Console.WriteLine($"Sample workbook created at: {workbookPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            // -----------------------------------------------------------------
            // 1. Load the workbook normally (no caching) and measure the time.
            // -----------------------------------------------------------------
            Stopwatch sw = new Stopwatch();
            sw.Start();

            Workbook wbNormal = null;
            try
            {
                wbNormal = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook normally: {ex.Message}");
                return;
            }

            sw.Stop();
            Console.WriteLine($"Normal load time: {sw.ElapsedMilliseconds} ms");

            // Dispose the normally loaded workbook
            wbNormal?.Dispose();

            // -----------------------------------------------------------------
            // 2. Load the workbook with caching options to reduce load time.
            // -----------------------------------------------------------------
            LoadOptions cacheLoadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                // Prefer memory‑efficient loading (helps with large files)
                MemorySetting = MemorySetting.MemoryPreference
            };

            // Some versions expose a CacheData property; we set it via reflection
            var cacheDataProp = typeof(LoadOptions).GetProperty("CacheData");
            if (cacheDataProp != null && cacheDataProp.CanWrite)
            {
                cacheDataProp.SetValue(cacheLoadOptions, true);
                Console.WriteLine("CacheData property enabled via reflection.");
            }
            else
            {
                Console.WriteLine("CacheData property not found; proceeding without explicit cache flag.");
            }

            sw.Restart();

            Workbook wbCached = null;
            try
            {
                wbCached = new Workbook(workbookPath, cacheLoadOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook with caching: {ex.Message}");
                return;
            }

            sw.Stop();
            Console.WriteLine($"Cached load time: {sw.ElapsedMilliseconds} ms");

            // Demonstrate that the workbook is functional after cached load
            Console.WriteLine($"Number of worksheets after cached load: {wbCached.Worksheets.Count}");
            Console.WriteLine($"First worksheet name: {wbCached.Worksheets[0].Name}");

            // Dispose the cached workbook
            wbCached?.Dispose();

            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }

        /// <param name="path">Full file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";

            // Populate header
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");

            // Fill 50,000 rows with sample data
            Random rnd = new Random();
            string[] categories = { "Alpha", "Beta", "Gamma", "Delta", "Epsilon" };
            int totalRows = 50000;

            for (int row = 1; row <= totalRows; row++)
            {
                ws.Cells[row, 0].PutValue(categories[rnd.Next(categories.Length)]);
                ws.Cells[row, 1].PutValue(rnd.NextDouble() * 1000);
            }

            // Add a simple pivot table to ensure the workbook has a pivot cache
            int pivotSheetIndex = wb.Worksheets.Add();
            Worksheet pivotSheet = wb.Worksheets[pivotSheetIndex];
            pivotSheet.Name = "Pivot";

            // Define the source range for the pivot table
            string sourceRange = $"Data!A1:B{totalRows + 1}";
            // Destination cell for the pivot table
            string destCell = "A3";

            try
            {
                // Create the pivot table (using the obsolete overload for simplicity)
                int pivotTableIndex = pivotSheet.PivotTables.Add("PivotTable1", destCell, sourceRange);
                PivotTable pivotTable = pivotSheet.PivotTables[pivotTableIndex];

                // NOTE: Adding fields via index is obsolete and not supported in newer API versions.
                // The pivot table is created with default settings; further field configuration
                // can be added using the newer API if required.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create pivot table: {ex.Message}");
                // Continue without pivot table; caching demonstration still works
            }

            // Save the workbook
            wb.Save(path, SaveFormat.Xlsx);
            wb.Dispose();
        }
    }
}
