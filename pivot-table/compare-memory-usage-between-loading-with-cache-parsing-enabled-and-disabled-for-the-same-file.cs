// Title: Measure and compare memory consumption of loading an XLSX workbook with PivotCache parsing enabled vs disabled using Aspose.Cells for .NET
// Common Searches: how to benchmark memory usage of Aspose.Cells workbook loading with ParsingPivotCacheRecords | Aspose.Cells load options memory impact pivot cache parsing | C# compare memory footprint of loading Excel file with and without pivot cache parsing | measure GC memory difference when using LoadOptions ParsingPivotCacheRecords in Aspose.Cells | performance test Aspose.Cells workbook load memory consumption pivot cache
// Tags: ParsingPivotCacheRecords load options | Aspose.Cells memory profiling | pivot cache load impact | workbook load memory overhead .NET | GC memory measurement Aspose.Cells

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

// The example loads the same .xlsx file twice with Aspose.Cells Workbook, toggling the ParsingPivotCacheRecords property via LoadOptions (using reflection). It records memory before and after each load with GC.GetTotalMemory, calculates the difference, and prints the memory usage for both scenarios along with a simple comparison.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Path to the Excel file to be tested.
            // Change this path to point to an existing .xlsx file on your machine.
            string excelFilePath = "sample.xlsx";

            if (!File.Exists(excelFilePath))
            {
                Console.WriteLine($"Error: The file \"{excelFilePath}\" does not exist.");
                return;
            }

            // First load: cache parsing disabled (default)
            long memoryUsedWithoutCache = LoadWorkbookAndMeasureMemory(excelFilePath, parsingEnabled: false);
            Console.WriteLine($"Memory used when ParsingPivotCacheRecords = false : {memoryUsedWithoutCache:N0} bytes");

            // Second load: cache parsing enabled
            long memoryUsedWithCache = LoadWorkbookAndMeasureMemory(excelFilePath, parsingEnabled: true);
            Console.WriteLine($"Memory used when ParsingPivotCacheRecords = true  : {memoryUsedWithCache:N0} bytes");

            // Simple comparison
            if (memoryUsedWithCache > memoryUsedWithoutCache)
            {
                Console.WriteLine("Enabling cache parsing increased memory consumption.");
            }
            else if (memoryUsedWithCache < memoryUsedWithoutCache)
            {
                Console.WriteLine("Enabling cache parsing decreased memory consumption.");
            }
            else
            {
                Console.WriteLine("Memory consumption is identical in both scenarios.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }

    /// <param name="filePath">Path to the Excel file.</param>
    /// <param name="parsingEnabled">True to enable cache parsing, false to disable.</param>
    /// <returns>Memory used (bytes) for the load operation.</returns>
    private static long LoadWorkbookAndMeasureMemory(string filePath, bool parsingEnabled)
    {
        // Force a full garbage collection before measurement to get a clean baseline.
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        // Record memory before loading.
        long memoryBefore = GC.GetTotalMemory(forceFullCollection: true);

        try
        {
            // Configure load options.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

            // Attempt to set the ParsingPivotCacheRecords property via reflection.
            // This property may not exist in older Aspose.Cells versions.
            PropertyInfo prop = typeof(LoadOptions).GetProperty("ParsingPivotCacheRecords",
                BindingFlags.Public | BindingFlags.Instance);
            if (prop != null && prop.CanWrite)
            {
                prop.SetValue(loadOptions, parsingEnabled);
            }

            // Load the workbook.
            Workbook workbook = new Workbook(filePath, loadOptions);

            // Perform a lightweight operation to ensure the workbook is fully materialized.
            string sheetName = workbook.Worksheets[0].Name;
            Console.WriteLine($"Loaded workbook (ParsingPivotCacheRecords={parsingEnabled}) – first sheet: {sheetName}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while loading workbook with ParsingPivotCacheRecords={parsingEnabled}: {ex.Message}");
            // Return a sentinel value indicating failure.
            return -1;
        }

        // Record memory after loading.
        long memoryAfter = GC.GetTotalMemory(forceFullCollection: true);

        // Return the difference.
        return memoryAfter - memoryBefore;
    }
}
