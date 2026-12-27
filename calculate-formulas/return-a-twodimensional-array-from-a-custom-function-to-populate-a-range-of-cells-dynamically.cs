using System;
using Aspose.Cells;

namespace AsposeCellsCustomFunctionDemo
{
    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Prepare sample data (same as the original custom function would return)
                object[,] data = new object[,]
                {
                    { "Item1", 10, DateTime.Today },
                    { "Item2", 20, DateTime.Today.AddDays(1) },
                    { "Item3", 30, DateTime.Today.AddDays(2) }
                };

                // Write the 2‑dimensional array starting at cell B2
                // The array has 3 rows and 3 columns, so it will fill B2:D4
                sheet.Cells.ImportTwoDimensionArray(data, 1, 1); // Row index 1 (B2), Column index 1 (B)

                // Save the workbook
                string outputPath = "CustomFunctionArrayOutput.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}