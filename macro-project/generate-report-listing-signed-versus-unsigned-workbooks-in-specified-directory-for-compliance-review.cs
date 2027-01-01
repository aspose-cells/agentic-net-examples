using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace WorkbookSignatureReport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the directory to scan
            string targetDirectory;
            if (args.Length > 0)
            {
                targetDirectory = args[0];
            }
            else
            {
                Console.Write("Enter the full path of the directory to scan: ");
                targetDirectory = (Console.ReadLine() ?? string.Empty).Trim('"');
            }

            if (string.IsNullOrWhiteSpace(targetDirectory) || !Directory.Exists(targetDirectory))
            {
                Console.WriteLine("The specified directory does not exist.");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm" };

            // Prepare the report data
            var reportLines = new List<string>();
            reportLines.Add("FilePath,DigitalSigned,VbaSigned");

            // Scan files
            foreach (string filePath in Directory.EnumerateFiles(targetDirectory, "*.*", SearchOption.AllDirectories))
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // skip non‑Excel files

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipped): {filePath}");
                    continue;
                }

                bool digitalSigned = false;
                bool vbaSigned = false;
                bool loadSuccess = false;

                try
                {
                    // Load the workbook. VBA projects are loaded automatically for macro‑enabled files.
                    var loadOptions = new LoadOptions(LoadFormat.Auto);
                    using (var workbook = new Workbook(filePath, loadOptions))
                    {
                        // Digital signature status
                        digitalSigned = workbook.IsDigitallySigned;

                        // VBA project signature status (if a VBA project exists)
                        if (workbook.VbaProject != null)
                        {
                            vbaSigned = workbook.VbaProject.IsSigned;
                        }

                        loadSuccess = true;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{filePath}': {ex.Message}");
                }

                if (loadSuccess)
                {
                    string line = $"{EscapeCsv(filePath)},{digitalSigned},{vbaSigned}";
                    reportLines.Add(line);
                    Console.WriteLine($"Processed: {Path.GetFileName(filePath)} | DigitalSigned: {digitalSigned} | VbaSigned: {vbaSigned}");
                }
                else
                {
                    // Record failure as error status
                    string line = $"{EscapeCsv(filePath)},Error,Error";
                    reportLines.Add(line);
                }
            }

            // Write CSV report
            string reportPath = Path.Combine(targetDirectory, "WorkbookSignatureReport.csv");
            try
            {
                File.WriteAllLines(reportPath, reportLines);
                Console.WriteLine($"\nReport written to: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write report file: {ex.Message}");
            }
        }

        /// <summary>
        /// Escapes a CSV field by wrapping it in double quotes if needed and escaping internal quotes.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n"))
            {
                return $"\"{field.Replace("\"", "\"\"")}\"";
            }
            return field;
        }
    }
}