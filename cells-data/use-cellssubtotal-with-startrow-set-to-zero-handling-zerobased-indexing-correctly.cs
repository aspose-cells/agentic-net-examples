using System;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data starting at row 0 (A1) – zero‑based indexing
                // Header row
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Amount");

                // Data rows
                worksheet.Cells["A2"].PutValue("Group A");
                worksheet.Cells["A3"].PutValue("Group B");
                worksheet.Cells["A4"].PutValue("Group A");
                worksheet.Cells["A5"].PutValue("Group B");

                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(80);
                worksheet.Cells["B4"].PutValue(150);
                worksheet.Cells["B5"].PutValue(70);

                // Define the cell area for the subtotal operation.
                // This area starts at row 0 (A1) and ends at row 4 (B5) – zero‑based indexing.
                CellArea area = CellArea.CreateCellArea("A1", "B5");

                // Apply subtotals:
                //   startColumn = 0  -> group by the first column ("Category")
                //   function    = Sum -> sum the values in the subtotal column
                //   totalList   = new int[] { 1 } -> apply subtotal to the second column ("Amount")
                //   replace     = true -> replace any existing subtotals in the range
                //   pageBreaks  = false -> do not insert page breaks
                //   summaryBelowData = true -> place the summary rows below the data
                worksheet.Cells.Subtotal(
                    area,
                    0,                                 // startColumn (zero‑based)
                    ConsolidationFunction.Sum,         // function
                    new int[] { 1 },                   // totalList (zero‑based column indices)
                    true,                              // replace existing subtotals
                    false,                             // page breaks
                    true                               // summary below data
                );

                // Retrieve the applied subtotal setting to verify parameters
                SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(area);
                Console.WriteLine("Subtotal applied:");
                Console.WriteLine($"  GroupBy (zero‑based column index): {setting.GroupBy}");
                Console.WriteLine($"  TotalList column index: {setting.TotalList[0]}");
                Console.WriteLine($"  SummaryBelowData: {setting.SummaryBelowData}");

                // Save the workbook to verify the result visually
                string outputPath = "SubtotalDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}