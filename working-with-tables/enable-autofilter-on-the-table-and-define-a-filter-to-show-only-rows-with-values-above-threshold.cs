using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsAutoFilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "filtered.xlsx";

            // Threshold value for the filter (rows with values greater than this will be shown)
            double threshold = 50.0;

            Workbook workbook; // Will be assigned in the loading/creation block

            try
            {
                // Load an existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a sample workbook with test data...");

                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells cells = ws.Cells;

                    // Header row
                    cells["A1"].PutValue("ID");
                    cells["B1"].PutValue("Name");
                    cells["C1"].PutValue("Score");

                    // Sample data rows
                    object[,] data = new object[,]
                    {
                        { 1, "Alice",   45 },
                        { 2, "Bob",     78 },
                        { 3, "Charlie", 62 },
                        { 4, "Diana",   30 },
                        { 5, "Eve",     90 }
                    };
                    cells["A2"].PutValue(data);
                }

                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the used range of the worksheet
                int lastRow = worksheet.Cells.MaxDataRow;      // zero‑based index
                int lastCol = worksheet.Cells.MaxDataColumn;   // zero‑based index

                // Build the address string for the range (e.g., "A1:C6")
                string rangeAddress = $"A1:{CellsHelper.CellIndexToName(lastRow, lastCol)}";

                // Enable AutoFilter on the determined range
                worksheet.AutoFilter.Range = rangeAddress;

                // Apply a filter on the third column (Score) to show rows where Score > threshold
                // Column index is zero‑based, so column C is index 2
                string criteria = ">" + threshold;
                worksheet.AutoFilter.AddFilter(2, criteria);

                // Refresh the filter to apply the criteria
                worksheet.AutoFilter.Refresh();

                // Save the filtered workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Filtered workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}