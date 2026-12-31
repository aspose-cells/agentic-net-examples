using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace ValidateDateColumnE
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        ///   args[0] - input Excel file path (e.g., "input.xlsx")
        ///   args[1] - output Excel file path (e.g., "output.xlsx")
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ValidateDateColumnE <inputFile> <outputFile>");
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

                // We'll validate the first worksheet; modify as needed for multiple sheets
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Determine the last used row in column E (index 4)
                int maxRow = cells.MaxDataRow;
                const int columnEIndex = 4; // Zero‑based index for column E

                List<int> invalidRows = new List<int>();
                const string requiredFormat = "yyyy-MM-dd";

                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = cells[row, columnEIndex];
                    if (cell == null || cell.Type == CellValueType.IsNull)
                        continue; // Empty cell – skip

                    string cellText = cell.StringValue?.Trim();

                    if (string.IsNullOrEmpty(cellText))
                        continue; // Treat empty string as valid

                    bool isValid = false;

                    // Try to parse as DateTime using the exact format
                    if (DateTime.TryParseExact(cellText, requiredFormat, CultureInfo.InvariantCulture,
                                               DateTimeStyles.None, out DateTime dtParsed))
                    {
                        isValid = true;
                    }
                    else if (cell.Type == CellValueType.IsDateTime)
                    {
                        // Cell stores a DateTime value; format it and compare
                        DateTime dt = cell.DateTimeValue;
                        string formattedString = dt.ToString(requiredFormat, CultureInfo.InvariantCulture);
                        isValid = formattedString.Equals(cellText, StringComparison.Ordinal);
                    }

                    if (!isValid)
                    {
                        // Record the 1‑based row number for user friendliness
                        invalidRows.Add(row + 1);
                    }
                }

                if (invalidRows.Count > 0)
                {
                    Console.WriteLine("Validation failed. The following rows in column E do not match the required format (yyyy-MM-dd):");
                    Console.WriteLine(string.Join(", ", invalidRows));
                    Console.WriteLine("Workbook will NOT be saved.");
                }
                else
                {
                    // All dates are valid – save the workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Validation succeeded. Workbook saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}