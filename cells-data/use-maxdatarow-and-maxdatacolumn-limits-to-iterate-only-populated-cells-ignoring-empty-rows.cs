using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "Input.xlsx";
            const string outputPath = "Output.xlsx";

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {Path.GetFullPath(inputPath)}");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the limits of populated data
            int maxRow = worksheet.Cells.MaxDataRow;       // Zero‑based index of the last row containing data
            int maxColumn = worksheet.Cells.MaxDataColumn; // Zero‑based index of the last column containing data

            // Iterate only over rows that actually contain data
            for (int row = 0; row <= maxRow; row++)
            {
                // Iterate over columns up to the last populated column
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell cell = worksheet.Cells[row, col];

                    // Process only non‑empty cells (value not null)
                    if (cell.Value != null)
                    {
                        // Example processing: output cell address and value
                        Console.WriteLine($"Cell {cell.Name}: {cell.Value}");
                    }
                }
            }

            // Save the workbook after processing (optional)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}