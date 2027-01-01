using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            using (Workbook workbook = new Workbook(inputPath))
            {
                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Define source and destination row indices (zero‑based)
                // Example: copy rows 1‑3 (A2:C4) to start at row 5 (A6)
                int sourceRowIndex = 1;        // Row 2 in Excel (zero‑based)
                int destinationRowIndex = 5;   // Row 6 in Excel (zero‑based)
                int rowNumber = 3;             // Number of rows to copy

                // Perform the copy operation.
                // For GridDesktop/GridWeb worksheets the overload requires the source Cells object.
                worksheet.Cells.CopyRows(worksheet.Cells, sourceRowIndex, destinationRowIndex, rowNumber);
                Console.WriteLine($"Copied {rowNumber} rows from index {sourceRowIndex} to {destinationRowIndex}.");

                // Recalculate all formulas in the workbook to reflect the copied data
                workbook.CalculateFormula();
                Console.WriteLine("Workbook formulas recalculated.");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}