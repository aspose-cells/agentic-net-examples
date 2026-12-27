using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet and the target cell (B2)
            Worksheet sheet = workbook.Worksheets[0];
            Cell targetCell = sheet.Cells["B2"];

            // If the condition is met, skip calculation; otherwise, calculate formulas
            if (targetCell.Value != null && targetCell.Value.ToString() == "100")
            {
                Console.WriteLine("Condition met (B2 = 100). Skipping calculation.");
            }
            else
            {
                // Perform full calculation of the workbook
                workbook.CalculateFormula();
                Console.WriteLine("Workbook calculation completed.");
            }

            // Save the workbook after (potential) calculation
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Handle any unexpected errors gracefully
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}