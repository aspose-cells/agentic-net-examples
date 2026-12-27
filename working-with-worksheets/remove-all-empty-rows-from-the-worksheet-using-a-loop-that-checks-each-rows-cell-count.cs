using System;
using System.IO;
using Aspose.Cells;

namespace RemoveEmptyRowsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Work with the first worksheet (index 0).
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the range of rows that actually contain data.
                // MinDataRow/MaxDataRow are zero‑based indexes.
                int firstDataRow = cells.MinDataRow;
                int lastDataRow = cells.MaxDataRow;

                // Iterate from the bottom up so that row deletions do not affect the loop index.
                for (int rowIndex = lastDataRow; rowIndex >= firstDataRow; rowIndex--)
                {
                    // Retrieve the Row object.
                    Row row = cells.Rows[rowIndex];

                    // Row.IsBlank tells whether the row contains any data.
                    // If the row is blank, remove it.
                    if (row.IsBlank)
                    {
                        // Remove the entire row.
                        cells.DeleteRow(rowIndex);
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Empty rows removed successfully. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}