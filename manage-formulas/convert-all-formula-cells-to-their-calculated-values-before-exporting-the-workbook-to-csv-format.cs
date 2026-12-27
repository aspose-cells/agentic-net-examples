using System;
using System.IO;
using Aspose.Cells;

namespace ConvertFormulasToValuesCsv
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Input Excel file path (required)
        ///   2. Output CSV file path (optional, defaults to same folder with .csv extension)
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ConvertFormulasToValuesCsv <input.xlsx> [output.csv]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath;
            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                outputPath = Path.Combine(directory, fileNameWithoutExt + ".csv");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Iterate through each worksheet and replace formulas with their calculated values
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Get the maximum used row and column to limit iteration
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // If the cell contains a formula, replace it with its calculated value
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                // Preserve the calculated value
                                object calculatedValue = cell.Value;
                                // Clear the formula and set the value back
                                cell.PutValue(calculatedValue);
                            }
                        }
                    }
                }

                // Save the workbook as CSV. Aspose.Cells will export the first worksheet by default.
                // If you need to export all worksheets, you must save each one separately.
                workbook.Save(outputPath, SaveFormat.Csv);

                Console.WriteLine($"Successfully saved CSV file to \"{outputPath}\".");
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