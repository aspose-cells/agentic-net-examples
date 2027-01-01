using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetPrintAreaReport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path
            string workbookPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel workbook: ");
                workbookPath = Console.ReadLine()?.Trim('"');

                if (string.IsNullOrEmpty(workbookPath) || !File.Exists(workbookPath))
                {
                    Console.WriteLine("Error: The specified file does not exist.");
                    return;
                }
            }

            // Prepare the output report file (CSV format)
            string reportPath = Path.Combine(
                Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(workbookPath) + "_PrintAreaReport.csv");

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // Open the report file for writing
                    using (StreamWriter writer = new StreamWriter(reportPath, false))
                    {
                        // Write CSV header
                        writer.WriteLine("WorksheetName,PrintArea,PrintTitleRows");

                        // Iterate through each worksheet
                        foreach (Worksheet sheet in workbook.Worksheets)
                        {
                            // Access the PageSetup object
                            PageSetup pageSetup = sheet.PageSetup;

                            // Retrieve PrintArea and PrintTitleRows (may be null or empty)
                            string printArea = string.IsNullOrWhiteSpace(pageSetup.PrintArea) ? "None" : pageSetup.PrintArea;
                            string titleRows = string.IsNullOrWhiteSpace(pageSetup.PrintTitleRows) ? "None" : pageSetup.PrintTitleRows;

                            // Write to CSV
                            writer.WriteLine($"{EscapeCsv(sheet.Name)},{EscapeCsv(printArea)},{EscapeCsv(titleRows)}");

                            // Also output to console for immediate feedback
                            Console.WriteLine($"Worksheet: {sheet.Name}");
                            Console.WriteLine($"  Print Area      : {printArea}");
                            Console.WriteLine($"  Print Title Rows: {titleRows}");
                            Console.WriteLine();
                        }
                    }
                }

                Console.WriteLine($"Report successfully generated at: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the report:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a string for safe inclusion in a CSV file.
        /// Encloses the value in double quotes if it contains a comma, quote, or newline.
        /// Double quotes inside the value are escaped by doubling them.
        /// </summary>
        private static string EscapeCsv(string value)
        {
            if (value == null)
                return "";

            bool mustQuote = value.Contains(",") || value.Contains("\"") || value.Contains("\r") || value.Contains("\n");
            if (mustQuote)
            {
                string escaped = value.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return value;
            }
        }
    }
}