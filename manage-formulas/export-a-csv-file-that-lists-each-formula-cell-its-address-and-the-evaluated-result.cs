using System;
using System.IO;
using Aspose.Cells;

namespace ExportFormulaCsv
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input CSV file path and output CSV file path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ExportFormulaCsv <inputCsvPath> <outputCsvPath>");
                return;
            }

            string inputCsvPath = args[0];
            string outputCsvPath = args[1];

            if (!File.Exists(inputCsvPath))
            {
                Console.WriteLine($"Error: Input file \"{inputCsvPath}\" does not exist.");
                return;
            }

            try
            {
                // Configure load options to treat text starting with '=' as formulas
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = ',',          // Assuming comma‑separated values
                    HasFormula = true        // Enable formula parsing
                };

                // Load the CSV into a workbook
                Workbook workbook = new Workbook(inputCsvPath, loadOptions);

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Prepare to write the result CSV
                using (StreamWriter writer = new StreamWriter(outputCsvPath, false, System.Text.Encoding.UTF8))
                {
                    // Write header
                    writer.WriteLine("Address,Formula,Result");

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Determine the used range to avoid scanning empty rows/columns
                        int maxRow = cells.MaxDataRow;
                        int maxCol = cells.MaxDataColumn;

                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = cells[row, col];

                                // Check if the cell contains a formula
                                if (cell.IsFormula)
                                {
                                    string address = cell.Name;               // e.g., "A1"
                                    string formula = cell.Formula;            // The formula text (including leading '=')
                                    string result = cell.Value?.ToString() ?? string.Empty;

                                    // Escape commas and double quotes for CSV compliance
                                    address = EscapeCsvField(address);
                                    formula = EscapeCsvField(formula);
                                    result = EscapeCsvField(result);

                                    writer.WriteLine($"{address},{formula},{result}");
                                }
                            }
                        }
                    }
                }

                Console.WriteLine($"Successfully exported formula information to \"{outputCsvPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a CSV field by surrounding it with double quotes if it contains a comma,
        /// double quote, or line break. Existing double quotes are escaped by doubling them.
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