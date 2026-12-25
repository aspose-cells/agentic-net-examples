using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMergePreserveFormulas
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure we have a workbook to work with.
                // If the input file does not exist, create a sample workbook with formulas.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook (input file is guaranteed to exist here)
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Example merge: merge cells B2:C3 (rows 1‑2, columns 1‑2)
                // This range includes a formula cell to demonstrate preservation.
                int firstRow = 1;      // Row index (0‑based) -> B2
                int firstColumn = 1;   // Column index (0‑based) -> B
                int totalRows = 2;     // Merge 2 rows (B2:C3)
                int totalColumns = 2;  // Merge 2 columns

                // Before merging, display the formula/value in the top‑left cell of the range
                Console.WriteLine($"Before merge - Cell B2 formula: {cells[firstRow, firstColumn].Formula}");
                Console.WriteLine($"Before merge - Cell B2 value: {cells[firstRow, firstColumn].StringValue}");

                // Perform the merge
                cells.Merge(firstRow, firstColumn, totalRows, totalColumns);
                Console.WriteLine($"Merged range starting at B2 spanning {totalRows} rows and {totalColumns} columns.");

                // After merging, the formula should still be present in the merged cell (top‑left corner)
                Console.WriteLine($"After merge - Merged cell B2 formula: {cells[firstRow, firstColumn].Formula}");
                Console.WriteLine($"After merge - Merged cell B2 value: {cells[firstRow, firstColumn].StringValue}");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with merged cells at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook containing a formula that will be used for the merge demonstration.
        /// </summary>
        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells c = ws.Cells;

                // Populate some data
                c["A2"].PutValue(10);
                c["A3"].PutValue(20);
                c["A4"].PutValue(30);

                // Place a formula that sums the three numbers
                c["B2"].Formula = "=SUM(A2:A4)";

                // Add a label for clarity
                c["A1"].PutValue("Values");
                c["B1"].PutValue("Sum");

                // Save the sample workbook
                wb.Save(path, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}