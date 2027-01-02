using System;
using System.Globalization;
using Aspose.Cells;

namespace ConvertStringNumericInFirstSheet
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ConvertStringNumericInFirstSheet <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Get the first worksheet
                Worksheet firstSheet = workbook.Worksheets[0];
                Cells cells = firstSheet.Cells;

                // Determine the used range
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                // Iterate through each cell in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Process only cells that currently hold a string
                        if (cell.Type == CellValueType.IsString)
                        {
                            string text = cell.StringValue?.Trim();

                            // Try to parse the string as a double using invariant culture
                            if (!string.IsNullOrEmpty(text) &&
                                double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                            {
                                // Replace the string with the numeric value
                                cell.PutValue(numericValue);
                            }
                        }
                    }
                }

                // Save the modified workbook; other worksheets remain untouched
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Conversion completed. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}