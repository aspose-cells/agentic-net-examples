// Title: Evaluate formulas in a specific cell range (A1:D20) using Aspose.Cells for .NET without full workbook recalculation
// Common Searches: Aspose.Cells C# evaluate formulas only in range A1:D20 | Calculate a subset of Excel formulas without full workbook recalculation using Aspose.Cells | How to replace formulas with their results in a specific cell area with Aspose.Cells .NET
// Tags: worksheet.CalculateFormula partial range evaluation | partial formula evaluation Aspose.Cells | replace formula with static value Aspose.Cells | evaluate Excel formulas in defined cell area C#

using System;
using Aspose.Cells;

// The example loads an Excel workbook, defines the cell area A1:D20, iterates through each cell in that range, and for cells that contain a formula it calls Worksheet.CalculateFormula to compute the result without triggering a full workbook recalculation. The calculated value replaces the original formula, and the workbook is saved.
class Program
{
    static void Main()
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed for your environment.
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can change the index or name as required).
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the target range A1:D20.
            // Row and column indexes are zero‑based.
            CellArea targetRange = new CellArea
            {
                StartRow = 0,      // Row 1 (A1)
                StartColumn = 0,   // Column A
                EndRow = 19,       // Row 20
                EndColumn = 3      // Column D
            };

            // Iterate through each cell in the defined range.
            for (int row = targetRange.StartRow; row <= targetRange.EndRow; row++)
            {
                for (int col = targetRange.StartColumn; col <= targetRange.EndColumn; col++)
                {
                    Cell cell = worksheet.Cells[row, col];

                    // Process only cells that contain a formula.
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        // Evaluate the formula using the worksheet's CalculateFormula method.
                        // This evaluates the formula in isolation, without triggering a full workbook recalculation.
                        object result = worksheet.CalculateFormula(cell.Formula);

                        // Replace the formula with its calculated value.
                        // If you need to keep the formula, comment out the following line.
                        cell.PutValue(result);
                    }
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Formulas in range A1:D20 have been evaluated and saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
