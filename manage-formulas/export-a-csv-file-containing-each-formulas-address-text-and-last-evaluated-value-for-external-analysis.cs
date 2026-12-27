using System;
using System.IO;
using Aspose.Cells;

namespace ExportFormulasToCsv
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output CSV path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ExportFormulasToCsv <inputWorkbookPath> <outputCsvPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are evaluated
                workbook.CalculateFormula();

                // Prepare the CSV writer
                using (StreamWriter writer = new StreamWriter(outputPath, false, System.Text.Encoding.UTF8))
                {
                    // Write CSV header
                    writer.WriteLine("Address,Formula,Value");

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Determine the used range
                        int maxRow = cells.MaxDataRow;
                        int maxCol = cells.MaxDataColumn;

                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = cells[row, col];

                                // A cell contains a formula if its Formula property is not empty
                                if (!string.IsNullOrEmpty(cell.Formula))
                                {
                                    string address = cell.Name; // e.g., "A1"
                                    string formula = cell.Formula; // raw formula text
                                    string value = cell.Value != null ? cell.Value.ToString() : string.Empty;

                                    // Escape fields that may contain commas or quotes
                                    address = EscapeCsvField(address);
                                    formula = EscapeCsvField(formula);
                                    value = EscapeCsvField(value);

                                    writer.WriteLine($"{address},{formula},{value}");
                                }
                            }
                        }
                    }
                }

                Console.WriteLine($"Successfully exported formulas to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a CSV field by surrounding it with double quotes if it contains
        /// a comma, double quote, or line break. Existing double quotes are doubled.
        /// </summary>
        private static string EscapeCsvField(string field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                field = field.Replace("\"", "\"\"");
                return $"\"{field}\"";
            }
            else
            {
                return field;
            }
        }
    }
}