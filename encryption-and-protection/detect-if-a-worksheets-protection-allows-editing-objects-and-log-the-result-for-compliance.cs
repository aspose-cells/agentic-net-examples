using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionCompliance
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Detects whether a worksheet allows editing of drawing objects when protected
        /// and logs the result for compliance auditing.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – path to the Excel workbook to evaluate.
        /// If omitted, the program looks for "input.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Prepare a simple log file
            string logFilePath = "compliance_log.txt";

            // Ensure the log file starts fresh each run
            File.WriteAllText(logFilePath, $"Compliance check started at {DateTime.UtcNow:u}{Environment.NewLine}");

            try
            {
                if (!File.Exists(workbookPath))
                {
                    string msg = $"Error: Workbook file not found at '{workbookPath}'.";
                    Console.WriteLine(msg);
                    File.AppendAllText(logFilePath, msg + Environment.NewLine);
                    Environment.ExitCode = 1;
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                // For this example we evaluate the first worksheet; adjust as needed.
                Worksheet worksheet = workbook.Worksheets[0];

                // Gather protection information
                bool isProtected = worksheet.IsProtected;
                Protection protection = worksheet.Protection;
                bool allowEditingObject = protection.AllowEditingObject;

                // Build the compliance message
                string complianceMessage = $"Worksheet '{worksheet.Name}': " +
                                           $"Protected = {isProtected}, " +
                                           $"AllowEditingObject = {allowEditingObject}.";

                // Output to console
                Console.WriteLine(complianceMessage);

                // Append to log file
                File.AppendAllText(logFilePath, complianceMessage + Environment.NewLine);

                // Additional compliance logic (example: flag non‑compliant worksheets)
                if (isProtected && !allowEditingObject)
                {
                    string warning = "Compliance Warning: Worksheet is protected but does NOT allow editing objects.";
                    Console.WriteLine(warning);
                    File.AppendAllText(logFilePath, warning + Environment.NewLine);
                }
                else if (!isProtected)
                {
                    string info = "Info: Worksheet is not protected; editing objects are unrestricted.";
                    Console.WriteLine(info);
                    File.AppendAllText(logFilePath, info + Environment.NewLine);
                }
                else
                {
                    string info = "Info: Worksheet protection permits editing objects – compliant with this rule.";
                    Console.WriteLine(info);
                    File.AppendAllText(logFilePath, info + Environment.NewLine);
                }

                // Clean up
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                // Capture any unexpected errors
                string errorMsg = $"Unexpected error: {ex.Message}";
                Console.WriteLine(errorMsg);
                File.AppendAllText(logFilePath, errorMsg + Environment.NewLine);
                Environment.ExitCode = 1;
            }
            finally
            {
                // Final log entry
                File.AppendAllText(logFilePath, $"Compliance check finished at {DateTime.UtcNow:u}{Environment.NewLine}");
            }
        }
    }
}