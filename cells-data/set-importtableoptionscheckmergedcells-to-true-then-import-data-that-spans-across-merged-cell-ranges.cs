using System;
using System.IO;
using Aspose.Cells;

class ImportMergedCellsExample
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Merge cells A1:C1 to simulate a merged range that will be imported into
            sheet.Cells.Merge(0, 0, 1, 3); // Row 0, Column 0, 1 row, 3 columns (A1:C1)

            // Prepare data that spans across the merged range.
            // The data array has the same number of columns as the merged range (3 columns).
            object[,] data = new object[,]
            {
                { "Header1", "Header2", "Header3" },
                { "Row1Col1", "Row1Col2", "Row1Col3" },
                { "Row2Col1", "Row2Col2", "Row2Col3" }
            };

            // Import the data starting at cell A1 (row 0, column 0).
            // Use a manual loop to avoid version‑specific ImportArray overload issues.
            int rows = data.GetLength(0);
            int cols = data.GetLength(1);
            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    sheet.Cells[i, j].PutValue(data[i, j]);
                }
            }

            // Define output file path
            string outputPath = "ImportMergedCellsResult.xlsx";

            // Ensure the directory for the output file exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook to a file
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}