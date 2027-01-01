// Title: Measure memory usage while loading an Excel workbook with ParsingPivotCacheRecords enabled in Aspose.Cells for .NET
// Common Searches: how to profile memory consumption of Aspose.Cells when loading a workbook with pivot cache parsing | C# code to compare process private memory before and after Workbook load using LoadOptions | using reflection to enable ParsingPivotCacheRecords in Aspose.Cells LoadOptions | determine memory impact of ParsingPivotCacheRecords property in Aspose.Cells .NET | measure private memory delta of .NET process during Excel file load with Aspose.Cells
// Tags: ParsingPivotCacheRecords LoadOptions usage | Aspose.Cells workbook memory profiling | C# process private memory measurement | pivot cache records loading impact | memory delta calculation .NET

using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using Aspose.Cells;

// The example captures the process's private memory before and after loading an Excel workbook, enables the ParsingPivotCacheRecords option via reflection when available, forces garbage collection, computes the memory delta, and prints formatted memory statistics, helping developers assess the memory impact of parsing pivot cache records with Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Path to the Excel file to be loaded.
        string filePath = "sample.xlsx";

        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" was not found.");
            return;
        }

        // -----------------------------------------------------------------
        // 1. Capture baseline memory usage.
        // -----------------------------------------------------------------
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        long memoryBefore = Process.GetCurrentProcess().PrivateMemorySize64;

        // -----------------------------------------------------------------
        // 2. Configure LoadOptions and enable parsing of pivot cache records.
        // -----------------------------------------------------------------
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

        // The property ParsingPivotCacheRecords may not exist in older versions.
        // Use reflection to set it when available.
        try
        {
            PropertyInfo prop = typeof(LoadOptions).GetProperty("ParsingPivotCacheRecords",
                BindingFlags.Public | BindingFlags.Instance);
            if (prop != null && prop.CanWrite)
            {
                prop.SetValue(loadOptions, true);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Warning: Unable to set ParsingPivotCacheRecords property. {ex.Message}");
        }

        // -----------------------------------------------------------------
        // 3. Load the workbook using the configured options.
        // -----------------------------------------------------------------
        Workbook workbook = null;
        try
        {
            workbook = new Workbook(filePath, loadOptions);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{filePath}\": {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 4. Capture memory usage after loading.
        // -----------------------------------------------------------------
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        long memoryAfter = Process.GetCurrentProcess().PrivateMemorySize64;
        long memoryDelta = memoryAfter - memoryBefore;

        // -----------------------------------------------------------------
        // 5. Output the results.
        // -----------------------------------------------------------------
        Console.WriteLine($"Memory before loading : {FormatBytes(memoryBefore)}");
        Console.WriteLine($"Memory after loading  : {FormatBytes(memoryAfter)}");
        Console.WriteLine($"Memory increase       : {FormatBytes(memoryDelta)}");
    }

    private static string FormatBytes(long bytes)
    {
        const long KB = 1024;
        const long MB = KB * 1024;
        const long GB = MB * 1024;

        if (bytes >= GB) return $"{(double)bytes / GB:0.##} GB";
        if (bytes >= MB) return $"{(double)bytes / MB:0.##} MB";
        if (bytes >= KB) return $"{(double)bytes / KB:0.##} KB";
        return $"{bytes} B";
    }
}
