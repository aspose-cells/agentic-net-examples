using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCellLogger
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Usage: AsposeCellsCellLogger.exe [excelFilePath]
        /// If no path is supplied, the program will look for "sample.xlsx" in the executable directory.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Determine the Excel file to load.
            string excelPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                excelPath = args[0];
            }
            else
            {
                excelPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");
            }

            // Validate the file existence.
            if (!File.Exists(excelPath))
            {
                Console.Error.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(excelPath);

                // Get the first worksheet (you can change the index or name as needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the used range boundaries.
                // MaxDataRow/MaxDataColumn are zero‑based indexes of the last non‑empty cell.
                int maxRow = worksheet.Cells.MaxDataRow;
                int maxColumn = worksheet.Cells.MaxDataColumn;

                Console.WriteLine($"Processing worksheet \"{worksheet.Name}\"");
                Console.WriteLine($"Used range: rows 0‑{maxRow}, columns 0‑{maxColumn}");
                Console.WriteLine();

                // Iterate through each cell in the used range.
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell cell = worksheet.Cells[row, col];

                        // Skip completely empty cells to avoid clutter (optional).
                        if (cell == null || cell.Value == null)
                        {
                            continue;
                        }

                        // Cell.Name returns the address in A1 notation (e.g., "B2").
                        string address = cell.Name;

                        // Convert the value to a readable string.
                        string valueString = ConvertCellValueToString(cell.Value);

                        // Log the address and value.
                        Console.WriteLine($"{address}: {valueString}");
                    }
                }

                Console.WriteLine();
                Console.WriteLine("Iteration completed successfully.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine($"An exception occurred while processing the file: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts a cell value to a string representation that handles common data types.
        /// </summary>
        /// <param name="value">The raw cell value.</param>
        /// <returns>A string suitable for logging.</returns>
        private static string ConvertCellValueToString(object value)
        {
            if (value == null)
                return string.Empty;

            // Handle DateTime specially to preserve formatting.
            if (value is DateTime dt)
                return dt.ToString("o"); // ISO 8601 format

            // For numeric types, use invariant culture to avoid locale‑dependent separators.
            if (value is double d)
                return d.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (value is float f)
                return f.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (value is decimal dec)
                return dec.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (value is int i)
                return i.ToString();
            if (value is long l)
                return l.ToString();

            // For boolean values.
            if (value is bool b)
                return b ? "TRUE" : "FALSE";

            // Default fallback.
            return value.ToString();
        }
    }
}