// Title: How to use Aspose.Cells DeleteOptions to preserve formula references while deleting rows and columns in C#
// Common Searches: Aspose.Cells C# delete a row while keeping formulas updated | Set DeleteOptions.UpdateReference to true in Aspose.Cells .NET | Delete columns without breaking cell references using Aspose.Cells | How to apply DeleteOptions when calling DeleteRows in Aspose.Cells | Preserve Excel formula links after removing rows with Aspose.Cells API
// Tags: Aspose.Cells DeleteOptions UpdateReference property | DeleteRows using DeleteOptions C# | DeleteColumns with reference preservation Aspose.Cells | Excel workbook row deletion reference update .NET | maintaining formula links after row removal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace DeleteOptionsDemo
{
    // The example loads an Excel workbook, creates a DeleteOptions object with UpdateReference enabled, deletes a specific row and column using DeleteRows and DeleteColumns that respect the options, and saves the modified file, ensuring formulas stay consistent.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust the path as needed.
            string inputPath = Path.Combine(Environment.CurrentDirectory, "input.xlsx");
            // Path to the output workbook.
            string outputPath = Path.Combine(Environment.CurrentDirectory, "output.xlsx");

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                // Get the first worksheet (you can change the index as required).
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Create a DeleteOptions instance to control reference updating.
                // ------------------------------------------------------------
                DeleteOptions deleteOptions = new DeleteOptions
                {
                    // When true, formulas that reference the deleted rows/columns
                    // will be automatically updated to reflect the new positions.
                    // Set to false if you want the references to remain unchanged.
                    UpdateReference = true
                };

                // Example: Delete the second row (zero‑based index = 1) using the options.
                // Parameters: startRow, totalRows, DeleteOptions
                worksheet.Cells.DeleteRows(1, 1, deleteOptions);

                // Example: Delete the third column (zero‑based index = 2) using the same options.
                // Parameters: startColumn, totalColumns, DeleteOptions
                worksheet.Cells.DeleteColumns(2, 1, deleteOptions);

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
