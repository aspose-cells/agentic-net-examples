using System;
using System.IO;
using Aspose.Cells;

namespace AutoFilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output file paths
                string inputPath = null;
                string outputPath = "AutoFilterResult.xlsx";

                if (args.Length >= 1)
                {
                    inputPath = args[0];
                }

                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }

                Workbook workbook;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Sample data with a header row
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Category");
                    ws.Cells["C1"].PutValue("Price");

                    ws.Cells["A2"].PutValue("Laptop");
                    ws.Cells["B2"].PutValue("Electronics");
                    ws.Cells["C2"].PutValue(1200);

                    ws.Cells["A3"].PutValue("Shirt");
                    ws.Cells["B3"].PutValue("Clothing");
                    ws.Cells["C3"].PutValue(45);

                    ws.Cells["A4"].PutValue("Phone");
                    ws.Cells["B4"].PutValue("Electronics");
                    ws.Cells["C4"].PutValue(800);

                    ws.Cells["A5"].PutValue("Pants");
                    ws.Cells["B5"].PutValue("Clothing");
                    ws.Cells["C5"].PutValue(60);
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the used range to set the AutoFilter correctly
                // If the worksheet already has data, use its max column/row; otherwise default to A1:C5
                int maxRow = worksheet.Cells.MaxDataRow;
                int maxCol = worksheet.Cells.MaxDataColumn;

                // Ensure at least one row (header) exists
                if (maxRow < 0 || maxCol < 0)
                {
                    Console.WriteLine("Worksheet contains no data. Exiting.");
                    return;
                }

                // Build the range string (e.g., "A1:C5")
                string startCell = CellsHelper.CellIndexToName(0, 0); // A1
                string endCell = CellsHelper.CellIndexToName(maxRow, maxCol);
                string autoFilterRange = $"{startCell}:{endCell}";

                Console.WriteLine($"Applying AutoFilter to range \"{autoFilterRange}\"...");

                // Enable AutoFilter on the header row (row index 0)
                worksheet.AutoFilter.Range = autoFilterRange;

                // Refresh the filter to make it active
                worksheet.AutoFilter.Refresh();

                // Save the workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("AutoFilter has been successfully applied and the workbook saved.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}