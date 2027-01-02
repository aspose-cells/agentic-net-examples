using System;
using System.IO;
using System.Globalization;
using Aspose.Cells;

namespace ConvertStringNumbers
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: ConvertStringNumbers.exe <inputWorkbookPath> <outputWorkbookPath>
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ConvertStringNumbers.exe <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file does not exist: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Cells cells = worksheet.Cells;

                    // Determine the used range
                    int maxRow = cells.MaxDataRow;
                    int maxColumn = cells.MaxDataColumn;

                    // Loop through each cell in the used range
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxColumn; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only cells that currently hold a string value
                            if (cell.Type == CellValueType.IsString)
                            {
                                string text = cell.StringValue?.Trim() ?? string.Empty;

                                // Quick pre‑check to avoid unnecessary parsing
                                if (IsPotentialNumber(text))
                                {
                                    // Attempt to parse the string as a double using invariant culture
                                    if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                                    {
                                        // Replace the string with the numeric value
                                        cell.PutValue(numericValue);
                                        Console.WriteLine($"Converted cell {cell.Name} in sheet \"{worksheet.Name}\" to numeric.");
                                    }
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Determines whether a string could represent a numeric value.
        /// This is a lightweight pre‑check to avoid unnecessary conversion attempts.
        /// </summary>
        private static bool IsPotentialNumber(string text)
        {
            if (string.IsNullOrEmpty(text))
                return false;

            // Use double.TryParse with invariant culture for a reliable check.
            return double.TryParse(text,
                                   NumberStyles.Any,
                                   CultureInfo.InvariantCulture,
                                   out _);
        }
    }
}