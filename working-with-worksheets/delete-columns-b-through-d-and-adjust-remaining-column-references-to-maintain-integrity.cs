using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        // Load the workbook from the input file.
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Select the worksheet to operate on (first worksheet in this example).
        Worksheet worksheet = workbook.Worksheets[0];

        // Delete columns B through D.
        // Column indexes are zero‑based: B = 1, C = 2, D = 3.
        // Total columns to delete = 3 (B, C, D).
        try
        {
            // The DeleteColumns method in some Aspose.Cells versions requires a third
            // boolean parameter indicating whether to update references. Set it to true.
            worksheet.Cells.DeleteColumns(1, 3, true);
            Console.WriteLine("Columns B through D have been deleted.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error deleting columns: {ex.Message}");
            return;
        }

        // Recalculate all formulas so that references adjust to the new column layout.
        try
        {
            workbook.CalculateFormula();
            Console.WriteLine("Formulas recalculated successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error recalculating formulas: {ex.Message}");
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}