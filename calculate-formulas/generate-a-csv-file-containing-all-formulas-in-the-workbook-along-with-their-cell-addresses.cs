using System;
using System.IO;
using Aspose.Cells;

namespace ExtractFormulasToCsv
{
    class Program
    {
        /// <summary>
        /// Escapes a string for CSV output.
        /// If the value contains a comma, double‑quote or line break it is wrapped in double quotes,
        /// and any existing double quotes are escaped by doubling them.
        /// </summary>
        private static string EscapeCsv(string value)
        {
            if (value == null)
                return string.Empty;

            bool mustQuote = value.Contains(",") || value.Contains("\"") || value.Contains("\r") || value.Contains("\n");
            if (mustQuote)
            {
                value = value.Replace("\"", "\"\"");
                return $"\"{value}\"";
            }
            return value;
        }

        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExtractFormulasToCsv <inputWorkbookPath> <outputCsvPath>");
                return;
            }

            string inputWorkbookPath = args[0];
            string outputCsvPath = args[1];

            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook file not found: {inputWorkbookPath}");
                return;
            }

            try
            {
                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(inputWorkbookPath);

                using (StreamWriter writer = new StreamWriter(outputCsvPath, false, System.Text.Encoding.UTF8))
                {
                    // Write CSV header
                    writer.WriteLine("CellAddress,Formula");

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Iterate through all used cells to avoid scanning the entire grid
                        foreach (Cell cell in cells)
                        {
                            // Check if the cell contains a formula
                            if (cell.IsFormula)
                            {
                                // Build the address in A1 style with sheet name prefix
                                string address = $"{sheet.Name}!{cell.Name}";

                                // Retrieve the formula string exactly as stored
                                string formula = cell.Formula;

                                // Write escaped CSV line
                                writer.WriteLine($"{EscapeCsv(address)},{EscapeCsv(formula)}");
                            }
                        }
                    }
                }

                Console.WriteLine($"Successfully exported formulas to CSV: {outputCsvPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}