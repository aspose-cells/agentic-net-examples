using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Delete rows 20 through 30 (1‑based). Aspose.Cells uses zero‑based indices.
            // Row 20 => index 19, total rows to delete = 11 (20‑30 inclusive)
            int firstRowIndex = 19;   // zero‑based index for row 20
            int rowsToDelete = 11;    // rows 20‑30 inclusive

            // Perform the deletion. This automatically updates any formulas that reference the removed rows.
            worksheet.Cells.DeleteRows(firstRowIndex, rowsToDelete);
            Console.WriteLine($"Deleted rows 20 through 30 (total {rowsToDelete} rows).");

            // Recalculate all formulas to reflect the new layout
            workbook.CalculateFormula();
            Console.WriteLine("Formulas recalculated.");

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors
            Console.Error.WriteLine($"An exception occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}