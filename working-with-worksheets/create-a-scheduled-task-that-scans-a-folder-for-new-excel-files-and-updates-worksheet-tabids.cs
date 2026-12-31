using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using Aspose.Cells;

class Program
{
    // Folder to monitor – change as needed
    private const string WatchFolder = @"C:\ExcelWatchFolder";

    // File extensions to consider as Excel files
    private static readonly string[] ExcelExtensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".csv" };

    // Interval between scans (in milliseconds)
    private const int ScanIntervalMs = 30_000; // 30 seconds

    // Keeps track of files that have already been processed
    private static readonly HashSet<string> ProcessedFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    static void Main(string[] args)
    {
        Console.WriteLine("=== Aspose.Cells TabId Updater ===");
        Console.WriteLine($"Monitoring folder: {WatchFolder}");
        Console.WriteLine("Press Ctrl+C to exit.");

        // Ensure the folder exists
        if (!Directory.Exists(WatchFolder))
        {
            Console.WriteLine($"Error: Folder \"{WatchFolder}\" does not exist.");
            return;
        }

        // Main loop – runs until the process is terminated
        while (true)
        {
            try
            {
                ScanAndProcessNewFiles();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error during scan: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }

            Thread.Sleep(ScanIntervalMs);
        }
    }

    /// <summary>
    /// Scans the watch folder for Excel files that have not been processed yet.
    /// For each new file, opens the workbook, updates each worksheet's TabId,
    /// and saves the workbook back to disk.
    /// </summary>
    private static void ScanAndProcessNewFiles()
    {
        var files = Directory.GetFiles(WatchFolder);
        foreach (var filePath in files)
        {
            // Skip files that are not Excel based on extension
            if (!IsExcelFile(filePath))
                continue;

            // Skip if already processed
            if (ProcessedFiles.Contains(filePath))
                continue;

            Console.WriteLine($"Found new Excel file: {Path.GetFileName(filePath)}");
            try
            {
                UpdateWorksheetTabIds(filePath);
                ProcessedFiles.Add(filePath);
                Console.WriteLine($"Successfully updated TabIds for \"{Path.GetFileName(filePath)}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                // Do not add to ProcessedFiles so it can be retried on next scan
            }
        }
    }

    /// <summary>
    /// Determines whether the given file path has an Excel extension.
    /// </summary>
    private static bool IsExcelFile(string path)
    {
        string ext = Path.GetExtension(path);
        foreach (var validExt in ExcelExtensions)
        {
            if (string.Equals(ext, validExt, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    /// <summary>
    /// Opens the workbook, assigns a unique TabId to each worksheet,
    /// and saves the workbook back to its original location.
    /// </summary>
    /// <param name="filePath">Full path to the Excel file.</param>
    private static void UpdateWorksheetTabIds(string filePath)
    {
        // Load the workbook (auto-detect format)
        Workbook workbook = new Workbook(filePath);

        // Generate TabIds – start from 1 and increment for each sheet
        // Ensure uniqueness within the workbook
        int nextTabId = 1;
        foreach (Worksheet ws in workbook.Worksheets)
        {
            ws.TabId = nextTabId;
            Console.WriteLine($"  Worksheet \"{ws.Name}\" assigned TabId {nextTabId}");
            nextTabId++;
        }

        // Save back to the same file (overwrites original)
        // Use the same format as the original file
        workbook.Save(filePath);
    }
}