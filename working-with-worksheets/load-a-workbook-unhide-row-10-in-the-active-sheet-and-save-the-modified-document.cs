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
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputPath);

            // Get the active worksheet (the one currently selected)
            Worksheet activeSheet = workbook.Worksheets[workbook.Worksheets.ActiveSheetIndex];

            // Row indices are zero‑based; row 10 corresponds to index 9
            int rowIndex = 9;

            // Ensure the row exists by accessing a cell in that row
            // This will create the row if it does not already exist
            activeSheet.Cells[rowIndex, 0].PutValue(activeSheet.Cells[rowIndex, 0].Value);

            // Unhide row 10
            Row row10 = activeSheet.Cells.Rows[rowIndex];
            if (row10 != null)
            {
                row10.IsHidden = false;
                Console.WriteLine("Row 10 has been unhidden.");
            }
            else
            {
                Console.WriteLine("Failed to retrieve row 10.");
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}