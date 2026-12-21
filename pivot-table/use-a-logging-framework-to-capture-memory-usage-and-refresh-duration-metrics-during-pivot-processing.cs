// Title: Log memory usage and execution time while refreshing an Aspose.Cells PivotTable in C#
// Common Searches: how to measure memory consumption of Aspose.Cells pivot cache refresh in C# | record execution time of PivotTable.CalculateData using Stopwatch in Aspose.Cells | log before and after GC.GetTotalMemory values during Aspose.Cells pivot processing | using a custom console logger to capture pivot refresh metrics with Aspose.Cells | benchmark Aspose.Cells pivot table refresh performance in .NET
// Tags: Aspose.Cells pivot cache refresh performance | C# memory profiling with GC.GetTotalMemory | Stopwatch timing for Aspose.Cells pivot calculation | console logging of Aspose.Cells operations | benchmarking Excel pivot generation with Aspose.Cells

using System;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotProcessingMetrics
{
    // The example creates a workbook, adds a PivotTable using Aspose.Cells, captures memory usage before and after refreshing the pivot cache and calculating data, measures the refresh duration with Stopwatch, logs all metrics via a simple console logger, and saves the resulting file.
    class Program
    {
        static void Main(string[] args)
        {
            var logger = new SimpleLogger();

            try
            {
                logger.Info("=== Pivot Processing Metrics Started ===");

                // Create a workbook with sample data
                using (var workbook = new Workbook())
                {
                    var sheet = workbook.Worksheets[0];
                    var cells = sheet.Cells;

                    // Header
                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Region");
                    cells["C1"].PutValue("Sales");

                    // Sample rows
                    string[] products = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                    string[] regions = { "North", "North", "North", "South", "South", "South" };
                    double[] sales = { 1200, 850, 430, 1500, 950, 620 };

                    for (int i = 0; i < products.Length; i++)
                    {
                        int row = i + 2; // Excel rows are 1‑based; row 2 is first data row
                        cells[$"A{row}"].PutValue(products[i]);
                        cells[$"B{row}"].PutValue(regions[i]);
                        cells[$"C{row}"].PutValue(sales[i]);
                    }

                    // Add a PivotTable using the non‑obsolete overload
                    string sourceRange = "A1:C7"; // includes header + 6 rows
                    var options = new PivotTableCreateOptions { IsXlsClassic = true };
                    // Destination cell E3 -> row index 2, column index 4 (zero‑based)
                    var pivotTable = sheet.PivotTables.Add(sourceRange, 2, 4, options);

                    // Configure fields
                    pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
                    pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
                    pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                    // Capture memory usage before refresh
                    long memoryBefore = GC.GetTotalMemory(forceFullCollection: true);
                    logger.Info($"Memory before pivot refresh: {memoryBefore:N0} bytes");

                    // Refresh pivot cache and calculate data while measuring duration
                    var stopwatch = Stopwatch.StartNew();

                    try
                    {
                        // Refresh the cache and calculate the pivot data
                        pivotTable.PivotCache.Refresh();
                        pivotTable.CalculateData();
                    }
                    catch (Exception ex)
                    {
                        logger.Error(ex, "Error during pivot refresh/calculation.");
                        throw; // re‑throw to be caught by outer handler
                    }

                    stopwatch.Stop();
                    logger.Info($"Pivot refresh and calculation duration: {stopwatch.ElapsedMilliseconds} ms");

                    // Capture memory usage after refresh
                    long memoryAfter = GC.GetTotalMemory(forceFullCollection: true);
                    logger.Info($"Memory after pivot refresh: {memoryAfter:N0} bytes");
                    logger.Info($"Memory delta: {(memoryAfter - memoryBefore):N0} bytes");

                    // Save the workbook (optional, for verification)
                    string outputPath = "PivotResult.xlsx";
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    logger.Info($"Workbook saved to '{outputPath}'");
                }

                logger.Info("=== Pivot Processing Metrics Completed Successfully ===");
            }
            catch (Exception ex)
            {
                logger.Error(ex, "An error occurred during pivot processing.");
            }
            finally
            {
                // Ensure all pending log messages are flushed before exit
                logger.Info("Application exiting.");
            }
        }
    }

    // Simple console logger to avoid external dependencies
    class SimpleLogger
    {
        public void Info(string message)
        {
            Console.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} | INFO  | {message}");
        }

        public void Error(string message)
        {
            Console.Error.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} | ERROR | {message}");
        }

        public void Error(Exception ex, string context)
        {
            Console.Error.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} | ERROR | {context} - {ex}");
        }
    }
}
