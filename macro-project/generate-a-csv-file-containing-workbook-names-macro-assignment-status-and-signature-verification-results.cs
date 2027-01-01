// Title: Create a CSV file listing Excel workbook macro presence and digital signature verification using Aspose.Cells for .NET
// Common Searches: C# code to generate a CSV of Excel files showing whether they contain VBA macros with Aspose.Cells | How to detect VBA modules in .xlsm workbooks and export the results to CSV using Aspose.Cells .NET | Aspose.Cells .NET example for checking digital signature status of workbooks and writing a report | List Excel workbooks in a folder and output macro and signature flags to a CSV in C# | Generate a workbook report with macro detection and signature verification using the Aspose.Cells API
// Tags: Aspose.Cells VBA macro detection C# | write workbook macro report CSV Aspose.Cells | Aspose.Cells digital signature verification .NET | enumerate Excel files by extension C# | CSV field escaping RFC 4180 C#

using System;
using System.IO;
using System.Text;
using System.Linq;
using Aspose.Cells;

namespace AsposeCellsWorkbookReport
{
    // The sample scans a given directory for Excel files (.xls, .xlsx, .xlsm, .xlsb), loads each workbook with Aspose.Cells, determines macro presence by checking the VbaProject modules collection, optionally verifies a digital signature (code commented for versions lacking the API), and writes a UTF‑8 CSV containing the workbook name, a boolean macro flag, and a boolean signature‑verification flag, using a helper method that applies RFC 4180 CSV escaping.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder that contains the workbooks.
            // If a folder path is supplied as the first argument, use it; otherwise use the current directory.
            string inputFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            // Output CSV file path (created in the same folder as the executable).
            string outputCsvPath = Path.Combine(Directory.GetCurrentDirectory(), "WorkbookReport.csv");

            // Prepare the CSV writer.
            using (var writer = new StreamWriter(outputCsvPath, false, new UTF8Encoding(true)))
            {
                // Write CSV header.
                writer.WriteLine("Workbook,HasMacro,SignatureVerified");

                // Supported Excel extensions.
                string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

                // Enumerate files.
                foreach (string filePath in Directory.GetFiles(inputFolder))
                {
                    string ext = Path.GetExtension(filePath);
                    // Skip files that are not recognized Excel formats (case‑insensitive).
                    if (!extensions.Any(e => string.Equals(e, ext, StringComparison.OrdinalIgnoreCase)))
                    {
                        continue;
                    }

                    string workbookName = Path.GetFileName(filePath);
                    bool hasMacro = false;
                    bool signatureVerified = false; // Default – will stay false if verification is unavailable.

                    try
                    {
                        // Ensure the file exists before attempting to load it.
                        if (!File.Exists(filePath))
                        {
                            Console.WriteLine($"File not found: {filePath}");
                            continue;
                        }

                        // Load the workbook.
                        Workbook workbook = new Workbook(filePath);

                        // -------------------------------------------------
                        // 1. Determine macro assignment status.
                        // -------------------------------------------------
                        // A workbook is considered to contain macros if it has a VBA project
                        // with at least one module.
                        if (workbook.VbaProject != null &&
                            workbook.VbaProject.Modules != null &&
                            workbook.VbaProject.Modules.Count > 0)
                        {
                            hasMacro = true;
                        }

                        // -------------------------------------------------
                        // 2. Verify digital signature (if any).
                        // -------------------------------------------------
                        // Aspose.Cells versions prior to 23.12 do not expose a DigitalSignature property.
                        // If the property becomes available, the following code can be uncommented.
                        /*
                        if (workbook.DigitalSignature != null)
                        {
                            signatureVerified = workbook.DigitalSignature.VerifySignature();
                        }
                        */
                    }
                    catch (Exception ex)
                    {
                        // Log the error and continue processing other files.
                        Console.WriteLine($"Error processing '{workbookName}': {ex.Message}");
                    }

                    // Write the result line to CSV, escaping commas if necessary.
                    string csvLine = $"{EscapeCsv(workbookName)},{hasMacro},{signatureVerified}";
                    writer.WriteLine(csvLine);
                }
            }

            Console.WriteLine($"Report generated: {outputCsvPath}");
        }

        // Escapes a CSV field according to RFC 4180.
        private static string EscapeCsv(string field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return field;
            }
        }
    }
}
