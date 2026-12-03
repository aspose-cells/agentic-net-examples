// Title: Calculate Standard Deviation subtotal for column H with bottom summary row using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# subtotal standard deviation column H example | How to place subtotal summary row at the bottom with Aspose.Cells | Group rows by column A and add StdDev subtotal using Aspose.Cells API | C# code to add StdDev subtotal to an Excel sheet with Aspose.Cells | Using cells.Subtotal to compute standard deviation and set summary below data | Create a sample workbook and add StdDev subtotal on the Score column with Aspose.Cells
// Tags: Aspose.Cells cells.Subtotal StdDev | Excel StdDev subtotal column H C# | bottom summary position Aspose.Cells | group by column A subtotal Aspose.Cells | create sample workbook Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalExample
{
    // The example loads (or creates) an Excel workbook, defines the data range, and uses Aspose.Cells' cells.Subtotal method to calculate a standard deviation subtotal for column H while grouping rows by column A. The summary row is inserted below the data, existing subtotals are replaced, and the workbook is saved to the output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook; create a sample one if the input file does not exist.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample input file created at '{inputPath}'.");
                }

                // Get the first worksheet and its cells collection.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Determine the data range (including header row).
                int headerRowIndex = 0;
                int lastDataRow = cells.MaxDataRow;
                int firstColumn = 0;
                int lastColumn = cells.MaxDataColumn;

                // Build the cell area for the subtotal operation.
                CellArea area = new CellArea
                {
                    StartRow = headerRowIndex,
                    EndRow = lastDataRow,
                    StartColumn = firstColumn,
                    EndColumn = lastColumn
                };

                // Column H (zero‑based index 7) is the target for the StdDev subtotal.
                int columnHIndex = 7;

                // Verify that column H exists within the data range.
                if (columnHIndex > lastColumn)
                {
                    Console.WriteLine("Column H is outside the data range. No subtotal will be added.");
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved without changes to '{outputPath}'.");
                    return;
                }

                // Group by column A (index 0).
                int groupByColumnIndex = 0;

                // Subtotal function: Standard Deviation.
                ConsolidationFunction subtotalFunction = ConsolidationFunction.StdDev;

                // Apply subtotal only to column H.
                int[] subtotalColumns = new int[] { columnHIndex };

                // Summary position: bottom (true = below data).
                bool isSummaryBelowData = true;

                // Replace existing subtotals (if any) and do not insert page breaks.
                bool replaceExisting = true;
                bool pageBreaks = false;

                // Apply the subtotal using the correct overload.
                cells.Subtotal(area, groupByColumnIndex, subtotalFunction, subtotalColumns,
                               isSummaryBelowData, replaceExisting, pageBreaks);

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Subtotal added using StdDev on column H. File saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Header row
            c[0, 0].PutValue("Category");
            c[0, 1].PutValue("Item");
            c[0, 2].PutValue("Quantity");
            c[0, 3].PutValue("Price");
            c[0, 4].PutValue("Discount");
            c[0, 5].PutValue("Tax");
            c[0, 6].PutValue("Total");
            c[0, 7].PutValue("Score"); // Column H (index 7)

            // Sample data rows
            string[] categories = { "A", "A", "B", "B", "A", "B" };
            Random rnd = new Random();
            for (int i = 0; i < 20; i++)
            {
                int row = i + 1;
                c[row, 0].PutValue(categories[i % categories.Length]); // Category
                c[row, 1].PutValue($"Item{row}");                     // Item
                c[row, 2].PutValue(rnd.Next(1, 20));                 // Quantity
                c[row, 3].PutValue(rnd.NextDouble() * 100);          // Price
                c[row, 4].PutValue(rnd.NextDouble() * 10);           // Discount
                c[row, 5].PutValue(rnd.NextDouble() * 5);            // Tax
                c[row, 6].Formula = $"=C{row + 1}*D{row + 1}";       // Total (simple formula)
                c[row, 7].PutValue(rnd.NextDouble() * 50);           // Score (column H)
            }

            return wb;
        }
    }
}
