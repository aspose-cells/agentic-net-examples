// Title: Log Ribbon Button Execution and Worksheet Name When Exporting a Workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to write ribbon button command to a log file | log export to PDF action from ribbon in Aspose.Cells .NET | record worksheet name and timestamp when saving PDF with Aspose.Cells | append execution details of custom ribbon command to a text file in C# | debug Aspose.Cells ribbon button by logging command and sheet name
// Tags: aspocells ribbon command logging | export workbook to pdf with aspocells c# | log worksheet name utc timestamp c# | append text file log aspocells | simulate ribbon button click aspocells

using System;
using System.IO;
using Aspose.Cells;

namespace RibbonButtonLoggingDemo
{
    // The example loads or creates a workbook, simulates a ribbon button click that triggers ExportToPdf to save the first worksheet as a PDF, and writes a log entry containing the command name, worksheet name, and UTC timestamp to a text file, creating required directories automatically.
    class Program
    {
        // Path to the log file – change as needed
        private const string LogFilePath = "ribbon_button_log.txt";

        // Path to the Excel template (optional)
        private const string TemplatePath = "template.xlsx";

        // Path for the exported PDF
        private const string ExportPdfPath = "ExportedSheet.pdf";

        static void Main(string[] args)
        {
            try
            {
                // Load or create a workbook
                Workbook workbook = LoadWorkbook(TemplatePath);

                // Simulate the ribbon button click that triggers PDF export
                SimulateButtonClick(workbook, "ExportToPdf");

                Console.WriteLine("Execution finished. Check the log file at: " + Path.GetFullPath(LogFilePath));
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Unexpected error: " + ex.Message);
            }
        }

        private static Workbook LoadWorkbook(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    return new Workbook(path);
                }
                else
                {
                    // Create a simple workbook with one sheet and sample data
                    var wb = new Workbook();
                    var sheet = wb.Worksheets[0];
                    sheet.Name = "SampleSheet";
                    sheet.Cells["A1"].PutValue("Hello");
                    sheet.Cells["B1"].PutValue("World");
                    return wb;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to load or create workbook: " + ex.Message);
                // Return an empty workbook to keep the program running
                return new Workbook();
            }
        }

        /// <summary>
        /// Handles the simulated button click based on the command name.
        /// </summary>
        private static void SimulateButtonClick(Workbook workbook, string commandName)
        {
            try
            {
                if (string.Equals(commandName, "ExportToPdf", StringComparison.OrdinalIgnoreCase))
                {
                    ExportToPdf(workbook, ExportPdfPath);
                }
                else
                {
                    Console.Error.WriteLine($"Unknown command: {commandName}");
                }

                // Log the action
                LogCommandExecution(commandName, workbook?.Worksheets[0]?.Name ?? "NoSheet");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Error during command simulation: " + ex.Message);
            }
        }

        /// <summary>
        /// Exports the first worksheet of the workbook to a PDF file.
        /// </summary>
        private static void ExportToPdf(Workbook workbook, string outputPath)
        {
            try
            {
                // Ensure the output directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Save as PDF
                workbook.Save(outputPath, SaveFormat.Pdf);
                Console.WriteLine($"Workbook exported to PDF at: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to export PDF: " + ex.Message);
            }
        }

        /// <summary>
        /// Writes a log entry for the executed command.
        /// </summary>
        private static void LogCommandExecution(string commandName, string sheetName)
        {
            string timeStamp = DateTime.UtcNow.ToString("o");
            string logEntry = $"[{timeStamp}] Command: {commandName}, Sheet: {sheetName}";

            try
            {
                // Ensure the log directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(LogFilePath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Append the log entry (creates the file if it does not exist)
                File.AppendAllText(LogFilePath, logEntry + Environment.NewLine);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to write log entry: " + ex.Message);
            }

            // Immediate console feedback
            Console.WriteLine("Logged: " + logEntry);
        }
    }
}
