// Title: Applying Aspose.Cells Subtotal with startRow=0 to group by the first column in C#
// Common Searches: Aspose.Cells C# subtotal startRow zero to group rows by first column | How to use Cells.Subtotal with zero‑based column index in .NET | C# code example retrieving SubtotalSetting after applying Subtotal in Aspose.Cells | Create subtotal rows without page breaks using Aspose.Cells Subtotal | Sum values in a specific column using Aspose.Cells Subtotal function
// Tags: Aspose.Cells Subtotal zero-based startRow | C# Cells.Subtotal sum consolidation function | CellArea creation from A1 notation Aspose.Cells | Retrieve SubtotalSetting after subtotal operation | Replace existing subtotals Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    // The example creates a workbook, adds a header and sample data, defines a CellArea covering A1:B5, and calls worksheet.Cells.Subtotal with startRow set to 0 to group by the first column and sum the second column using the Sum function. It replaces any existing subtotals, omits page breaks, places summary rows below each group, retrieves the SubtotalSetting to verify the configuration, and saves the file as SubtotalDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the output workbook will be saved
            const string outputPath = "SubtotalDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data
                // Header row
                worksheet.Cells["A1"].PutValue("Category");   // Column 0
                worksheet.Cells["B1"].PutValue("Value");      // Column 1

                // Data rows (zero‑based row indices start at 1 because row 0 is the header)
                worksheet.Cells["A2"].PutValue("Group A");    // Row 1
                worksheet.Cells["A3"].PutValue("Group B");    // Row 2
                worksheet.Cells["A4"].PutValue("Group A");    // Row 3
                worksheet.Cells["A5"].PutValue("Group B");    // Row 4

                worksheet.Cells["B2"].PutValue(100);          // Row 1
                worksheet.Cells["B3"].PutValue(200);          // Row 2
                worksheet.Cells["B4"].PutValue(300);          // Row 3
                worksheet.Cells["B5"].PutValue(400);          // Row 4

                // 3. Define the cell area that contains the data (including headers)
                // CellArea uses zero‑based indexes internally, but we can create it from A1 notation.
                CellArea area = CellArea.CreateCellArea("A1", "B5");

                // 4. Apply subtotals
                // startRow = 0  -> group by the first column ("Category")
                // ConsolidationFunction.Sum -> sum the values in the subtotal column
                // totalList = new int[] { 1 } -> apply subtotal to the second column (index 1)
                // replace = true -> replace any existing subtotals
                // pageBreaks = false -> do not insert page breaks
                // summaryBelowData = true -> place the summary row below each group
                worksheet.Cells.Subtotal(
                    area,
                    0,                                 // startRow (zero‑based column index to group by)
                    ConsolidationFunction.Sum,         // function to use for subtotal
                    new int[] { 1 },                   // columns to subtotal (zero‑based)
                    true,                              // replace existing subtotals
                    false,                             // do not add page breaks
                    true                               // place summary below data
                );

                // 5. Retrieve the SubtotalSetting to verify that the parameters were applied correctly
                SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(area);
                Console.WriteLine("Subtotal applied:");
                Console.WriteLine($"  GroupBy (zero‑based column index): {setting.GroupBy}");
                Console.WriteLine($"  SummaryBelowData: {setting.SummaryBelowData}");
                Console.WriteLine($"  TotalList (columns subtotaled): {setting.TotalList[0]}");

                // 6. Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception should be reported – do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
