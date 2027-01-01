// Title: How to log Aspose.Cells warning messages with timestamps to a file using IWarningCallback (C#)
// Common Searches: c# Aspose.Cells save workbook to HTML and capture unsupported feature warnings | using IWarningCallback to write Aspose.Cells warnings to a log file with timestamps | append Aspose.Cells warning messages to a text file during workbook save | how to implement a custom warning callback for Aspose.Cells in C# | log warning info from HtmlSaveOptions in Aspose.Cells to a file | timestamped warning log for unsupported formulas in Aspose.Cells
// Tags: custom IWarningCallback for Aspose.Cells | timestamped warning log C# | HtmlSaveOptions warning callback | append warning messages to log file | unsupported feature warning logging Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsWarningLogger
{
    // Custom warning callback that writes warnings to a log file with timestamps.
    // The example shows how to create a FileWarningCallback class that implements IWarningCallback and writes each warning's type, description, and an ISO‑8601 timestamp to a specified log file using a StreamWriter in append mode. The callback is attached to HtmlSaveOptions before saving a workbook that triggers a warning (PrintTitleRows not supported in HTML). All warnings generated during the save are recorded in 'warnings.log', and the callback can also log arbitrary messages such as exceptions.
    public class FileWarningCallback : IWarningCallback, IDisposable
    {
        private readonly string _logPath;
        private readonly StreamWriter _writer;

        public FileWarningCallback(string logPath)
        {
            _logPath = logPath ?? throw new ArgumentNullException(nameof(logPath));

            // Ensure the directory exists.
            string directory = Path.GetDirectoryName(_logPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Open the file in append mode so existing logs are preserved.
            _writer = new StreamWriter(new FileStream(_logPath, FileMode.Append, FileAccess.Write, FileShare.Read))
            {
                AutoFlush = true
            };
        }

        // This method is called by Aspose.Cells whenever a warning occurs.
        public void Warning(WarningInfo warningInfo)
        {
            if (warningInfo == null) return;

            string timestamp = DateTime.UtcNow.ToString("o"); // ISO 8601 format.
            string logEntry = $"{timestamp} | Type: {warningInfo.Type} | Description: {warningInfo.Description}";
            _writer.WriteLine(logEntry);
        }

        // Helper for logging arbitrary messages (e.g., exceptions).
        public void LogMessage(string message)
        {
            if (string.IsNullOrEmpty(message)) return;
            string timestamp = DateTime.UtcNow.ToString("o");
            _writer.WriteLine($"{timestamp} | {message}");
        }

        public void Dispose()
        {
            _writer?.Dispose();
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path for the warning log file.
            const string warningLogPath = "warnings.log";

            // Ensure any previous log is cleared for a clean run (optional).
            if (File.Exists(warningLogPath))
            {
                File.Delete(warningLogPath);
            }

            // Use the custom warning callback inside a using block to guarantee disposal.
            using (var warningCallback = new FileWarningCallback(warningLogPath))
            {
                try
                {
                    // ------------------------------------------------------------
                    // 1. Create a workbook with a feature that triggers a warning
                    //    when saved to HTML (PrintTitleRows is not supported in HTML).
                    // ------------------------------------------------------------
                    var workbook = new Workbook();
                    var sheet = workbook.Worksheets[0];

                    // Populate some data.
                    sheet.Cells["A1"].PutValue("Header");
                    sheet.Cells["A2"].PutValue(123);
                    sheet.Cells["A3"].PutValue(456);

                    // This setting generates a warning for HTML output.
                    sheet.PageSetup.PrintTitleRows = "$1:$1";

                    // ------------------------------------------------------------
                    // 2. Configure save options and attach the warning callback.
                    // ------------------------------------------------------------
                    var saveOptions = new HtmlSaveOptions
                    {
                        // Attach the custom callback.
                        WarningCallback = warningCallback
                    };

                    // Save the workbook; any warnings produced during the save
                    // will be routed to our FileWarningCallback.
                    const string htmlOutput = "WorkbookWithWarnings.html";
                    workbook.Save(htmlOutput, saveOptions);

                    Console.WriteLine($"Workbook saved to '{htmlOutput}'.");
                    Console.WriteLine($"Any warnings have been logged to '{warningLogPath}'.");
                }
                catch (Exception ex)
                {
                    // Log unexpected exceptions to the console and to the warning file.
                    Console.WriteLine($"An error occurred: {ex.Message}");
                    warningCallback.LogMessage($"Exception: {ex}");
                }
            }

            // ------------------------------------------------------------
            // 3. Display the logged warnings (optional, for demonstration).
            // ------------------------------------------------------------
            if (File.Exists(warningLogPath))
            {
                Console.WriteLine("\n--- Logged Warnings ---");
                foreach (var line in File.ReadAllLines(warningLogPath))
                {
                    Console.WriteLine(line);
                }
            }
            else
            {
                Console.WriteLine("\nNo warnings were logged.");
            }
        }
    }
}
