using System;
using System.IO;
using Aspose.Cells;

namespace TabIdLoggingDemo
{
    /// <summary>
    /// Provides functionality to change a worksheet's TabId while logging the original and new values.
    /// </summary>
    public static class TabIdLogger
    {
        // Log file is placed in the application base directory.
        public static readonly string LogFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TabIdChanges.log");
        private static readonly object LogLock = new object();

        /// <summary>
        /// Sets the TabId of the specified worksheet and records the change.
        /// </summary>
        /// <param name="worksheet">The worksheet whose TabId will be changed.</param>
        /// <param name="newTabId">The new TabId value to assign.</param>
        public static void SetTabId(Worksheet worksheet, int newTabId)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));

            int originalTabId = worksheet.TabId;
            worksheet.TabId = newTabId;
            LogChange(worksheet.Name, originalTabId, newTabId);
        }

        private static void LogChange(string sheetName, int originalTabId, int newTabId)
        {
            string logEntry = $"{DateTime.UtcNow:O} | Sheet: \"{sheetName}\" | Original TabId: {originalTabId} -> New TabId: {newTabId}";
            try
            {
                lock (LogLock)
                {
                    File.AppendAllText(LogFilePath, logEntry + Environment.NewLine);
                }
                Console.WriteLine(logEntry);
            }
            catch (Exception ex)
            {
                // Logging should not crash the application; report the issue.
                Console.WriteLine($"Failed to write log entry: {ex.Message}");
            }
        }

        /// <summary>
        /// Clears the existing log file. Call this at the start of a run if you want a fresh log.
        /// </summary>
        public static void ClearLog()
        {
            lock (LogLock)
            {
                try
                {
                    if (File.Exists(LogFilePath))
                    {
                        File.Delete(LogFilePath);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to clear log file: {ex.Message}");
                }
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Ensure Aspose.Cells license is applied if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Clear previous log entries for a clean run.
            TabIdLogger.ClearLog();

            // Path to the input workbook. Adjust as needed.
            string inputPath = "InputWorkbook.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" with {workbook.Worksheets.Count} worksheet(s).");

                // Example scenario: assign new TabId values sequentially starting from 100.
                int nextTabId = 100;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Log and set the new TabId using the helper.
                    TabIdLogger.SetTabId(sheet, nextTabId);
                    nextTabId++;
                }

                // Save the modified workbook.
                string outputPath = "OutputWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated TabIds to \"{outputPath}\".");
                Console.WriteLine($"All changes have been logged to \"{Path.GetFileName(TabIdLogger.LogFilePath)}\".");
            }
            catch (Exception ex)
            {
                // Capture any unexpected errors.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}