using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for the source and destination workbooks
        const string inputPath = "input.xlsx";
        const string outputPath = "output_frozen.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
            return;
        }

        try
        {
            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can change the index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Freeze the header rows.
            // Example: Freeze the first row (row 1). FreezePanes is called with the cell
            // that starts the unfrozen area. "A2" means rows above A2 (i.e., row 1) are frozen.
            // No columns are frozen, so freezedColumns = 0.
            worksheet.FreezePanes("A2", 1, 0);

            // Save the modified workbook to a new file
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved successfully with frozen header rows to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}