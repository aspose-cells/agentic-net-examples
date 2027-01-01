using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetLogger
{
    // Simple logging module that writes messages to a log file and the console.
    public static class LoggerModule
    {
        private static readonly string LogFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "WorksheetLog.txt");

        // Ensure the log file is clean at the start of the application.
        static LoggerModule()
        {
            try
            {
                if (File.Exists(LogFilePath))
                {
                    File.Delete(LogFilePath);
                }
                File.WriteAllText(LogFilePath, $"Worksheet Log - Created on {DateTime.Now}{Environment.NewLine}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to initialize log file: {ex.Message}");
            }
        }

        // Public method to log a message.
        public static void Log(string message)
        {
            try
            {
                string timestamped = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}";
                Console.WriteLine(timestamped);
                File.AppendAllText(LogFilePath, timestamped + Environment.NewLine);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Logging error: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the workbook to process.
                // If a file path is supplied as the first argument, load it; otherwise create a sample workbook.
                Workbook workbook;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    LoggerModule.Log($"Loading workbook from file: {args[0]}");
                    workbook = new Workbook(args[0]);
                }
                else
                {
                    LoggerModule.Log("No valid input file provided. Creating a sample workbook with three worksheets.");
                    workbook = CreateSampleWorkbook();
                }

                // Iterate through all worksheets and log each sheet name.
                LoggerModule.Log($"Workbook contains {workbook.Worksheets.Count} worksheet(s). Beginning iteration.");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    LoggerModule.Log($"Worksheet found: \"{sheet.Name}\"");
                }

                // Optionally, save the workbook to demonstrate that the program can also write files.
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ProcessedWorkbook.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                LoggerModule.Log($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                LoggerModule.Log($"Unhandled exception: {ex.Message}");
                LoggerModule.Log(ex.StackTrace ?? string.Empty);
            }
        }

        // Helper method that creates a workbook with a few named worksheets.
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Rename the default sheet.
            wb.Worksheets[0].Name = "Summary";

            // Add two more sheets.
            int sheetIndex1 = wb.Worksheets.Add();
            wb.Worksheets[sheetIndex1].Name = "Data";

            int sheetIndex2 = wb.Worksheets.Add();
            wb.Worksheets[sheetIndex2].Name = "Report";

            // Populate a couple of cells just to have content.
            wb.Worksheets["Summary"].Cells["A1"].PutValue("This is the summary sheet.");
            wb.Worksheets["Data"].Cells["A1"].PutValue("Data starts here.");
            wb.Worksheets["Report"].Cells["A1"].PutValue("Report generated.");

            return wb;
        }
    }
}