using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

class UpdateNamedRangeAndRecalculate
{
    static void Main()
    {
        try
        {
            // Load an existing workbook
            string inputPath = "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            Workbook workbook = new Workbook(inputPath);

            // Name of the range to update
            string rangeName = "MyNamedRange";

            // Retrieve the range object by its name
            AsposeRange range = workbook.Worksheets.GetRangeByName(rangeName);
            if (range == null)
            {
                Console.WriteLine($"Named range \"{rangeName}\" not found.");
                return;
            }

            // Get the first cell of the named range (adjust as needed)
            Worksheet sheet = range.Worksheet;
            Cell firstCell = sheet.Cells[range.FirstRow, range.FirstColumn];

            // Update the value of the first cell (or any cell within the range)
            firstCell.PutValue(12345); // Set your desired value here

            // Recalculate all formulas that depend on the updated range
            workbook.CalculateFormula();

            // Save the workbook with the changes
            string outputPath = "output.xlsx";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}