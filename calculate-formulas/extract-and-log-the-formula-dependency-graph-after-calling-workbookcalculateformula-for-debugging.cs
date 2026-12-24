using System;
using System.IO;
using Aspose.Cells;

class FormulaDependencyDemo
{
    static void Main()
    {
        const string inputPath = "Input.xlsx";
        const string outputPath = "Output.xlsx";

        try
        {
            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Calculate all formulas in the workbook.
            workbook.CalculateFormula();

            // Iterate through each worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through each cell in the worksheet.
                foreach (Cell cell in sheet.Cells)
                {
                    // Process only cells that contain a formula.
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        string cellName = cell.Name;

                        Console.WriteLine($"Worksheet: {sheet.Name}, Cell: {cellName}");
                        Console.WriteLine($"  Formula: {cell.Formula}");
                        Console.WriteLine(); // Blank line for readability.
                    }
                }
            }

            // Save the workbook after calculation.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}