// Title: Capture unsupported feature load warnings from an Aspose.Cells workbook and write them to a log file using C#
// Common Searches: C# example for logging Aspose.Cells workbook load warnings to a file | how to use IWarningCallback in Aspose.Cells to capture unsupported feature warnings | record Excel load warnings with Aspose.Cells LoadOptions in a .NET application | save Aspose.Cells load warning messages to a custom log file in C# | handle workbook loading warnings in Aspose.Cells using a custom warning callback
// Tags: Aspose.Cells load warning callback implementation | log workbook load warnings C# | unsupported feature warnings Aspose.Cells | custom IWarningCallback for Excel loading | LoadOptions warning handling Aspose.Cells | timestamped warning logging .NET

using System;
using System.IO;
using Aspose.Cells;

namespace WarningCaptureDemo
{
    // The sample clears any existing warnings.log, checks for the input.xlsx file, configures LoadOptions with a custom IWarningCallback that formats each WarningInfo and appends it (with a timestamp) to the log file, loads the workbook using these options, and logs any exceptions that occur during loading.
    class Program
    {
        // Path to the log file where warnings will be recorded
        private static readonly string LogFilePath = "warnings.log";

        static void Main(string[] args)
        {
            // Ensure a clean log at each run
            if (File.Exists(LogFilePath))
                File.Delete(LogFilePath);

            // Input workbook path – adjust as needed for your environment
            string inputPath = "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Log($"ERROR: Input file not found – {inputPath}");
                Console.WriteLine($"ERROR: Input file not found – {inputPath}");
                return;
            }

            // Configure load options with a custom warning callback
            LoadOptions loadOptions = new LoadOptions
            {
                WarningCallback = new LoadWarningCallback()
            };

            try
            {
                // Load the workbook; any unsupported‑feature warnings will be routed to the callback
                Workbook workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (Exception ex)
            {
                // Log any exception that occurs during loading
                Log($"EXCEPTION: {ex.GetType().Name} – {ex.Message}");
                Console.WriteLine($"EXCEPTION: {ex.GetType().Name} – {ex.Message}");
            }
        }

        // Simple helper to append a timestamped line to the log file
        private static void Log(string message)
        {
            string line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} - {message}";
            File.AppendAllText(LogFilePath, line + Environment.NewLine);
        }

        // Custom implementation of IWarningCallback to capture load warnings
        private class LoadWarningCallback : IWarningCallback
        {
            public void Warning(WarningInfo warningInfo)
            {
                // Build a detailed warning message
                string warningMessage = $"Warning Type: {warningInfo.Type}, Description: {warningInfo.Description}";

                // Record the warning in the log file
                Program.Log(warningMessage);

                // Optionally also write to console for immediate visibility
                Console.WriteLine(warningMessage);
            }
        }
    }
}
