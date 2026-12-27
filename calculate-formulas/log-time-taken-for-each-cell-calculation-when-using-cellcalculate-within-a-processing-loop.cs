using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];

            // Determine the used range
            int startRow = 0;
            int endRow = sheet.Cells.MaxDataRow;
            int startColumn = 0;
            int endColumn = sheet.Cells.MaxDataColumn;

            // Prepare calculation options (default settings)
            CalculationOptions calcOptions = new CalculationOptions();

            // Process each cell that contains a formula
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startColumn; col <= endColumn; col++)
                {
                    Cell cell = sheet.Cells[row, col];

                    // Skip cells without formulas
                    if (string.IsNullOrEmpty(cell.Formula))
                        continue;

                    // Measure calculation time for the cell
                    Stopwatch sw = Stopwatch.StartNew();
                    cell.Calculate(calcOptions);   // Perform calculation with options
                    sw.Stop();

                    // Log the time taken (in milliseconds)
                    Console.WriteLine($"Cell {cell.Name} calculated in {sw.Elapsed.TotalMilliseconds} ms.");
                }
            }

            // Save the workbook after processing
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}