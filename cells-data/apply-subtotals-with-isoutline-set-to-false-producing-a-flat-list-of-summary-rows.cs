// Title: Generate a flat list of subtotal rows without outlines in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create subtotal rows and hide outline | how to disable worksheet outline after applying subtotal in Aspose.Cells | C# example for flat list of subtotal summary rows with Aspose.Cells | using worksheet.IsOutlineShown false with Subtotal method in Aspose.Cells | retrieve SubtotalSetting options after applying subtotal in Aspose.Cells
// Tags: subtotal flat list Aspose.Cells | disable worksheet outline Aspose.Cells | retrieve subtotal setting C# | apply subtotal with grouping Aspose.Cells | excel xlsx subtotal without outline

using System;
using Aspose.Cells;

namespace SubtotalFlatListDemo
{
    // The sample creates a workbook, fills columns A (Category) and B (Amount) with data, defines a CellArea covering the range, applies a SUM subtotal grouped by the Category column, places summary rows below each group, sets worksheet.IsOutlineShown to false to produce a flat list of subtotal rows, retrieves the SubtotalSetting for verification, and saves the file as SubtotalFlatList.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // -----------------------------------------------------------------
                // 2. Populate sample data
                //    Column A : Category (grouping field)
                //    Column B : Amount (numeric field to subtotal)
                // -----------------------------------------------------------------
                Cells cells = worksheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Amount");

                // Sample rows
                string[] categories = { "A", "A", "A", "B", "B", "C", "C", "C", "C" };
                double[] amounts = { 100, 150, 200, 80, 120, 50, 75, 125, 100 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (A2, B2)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(amounts[i]);
                }

                // -----------------------------------------------------------------
                // 3. Define the cell area that contains the data (including header)
                // -----------------------------------------------------------------
                int lastRow = categories.Length + 1; // +1 for header
                CellArea area = CellArea.CreateCellArea(0, 0, lastRow, 1); // rows and columns are zero‑based

                // -----------------------------------------------------------------
                // 4. Apply subtotals
                //    - Group by the first column (Category) -> groupBy = 0
                //    - Use SUM as the consolidation function
                //    - Add subtotal for the second column (Amount) -> totalList = {1}
                //    - replace = true   (replace any existing subtotals)
                //    - pageBreaks = false (no page breaks)
                //    - summaryBelowData = true (summary rows appear below each group)
                // -----------------------------------------------------------------
                bool replace = true;
                bool pageBreaks = false;
                bool summaryBelowData = true;

                // Note: The current Aspose.Cells API does not include an 'isOutline' parameter.
                // Setting worksheet.IsOutlineShown = false after applying subtotals yields a flat list.
                worksheet.Cells.Subtotal(
                    area,
                    groupBy: 0,
                    function: ConsolidationFunction.Sum,
                    totalList: new int[] { 1 },
                    replace: replace,
                    pageBreaks: pageBreaks,
                    summaryBelowData: summaryBelowData);

                // -----------------------------------------------------------------
                // 5. Ensure the worksheet does not display outlines (produces flat list)
                // -----------------------------------------------------------------
                worksheet.IsOutlineShown = false;

                // -----------------------------------------------------------------
                // 6. Retrieve the SubtotalSetting to verify the applied options
                // -----------------------------------------------------------------
                SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(area);
                Console.WriteLine("Subtotal applied:");
                Console.WriteLine($"  GroupBy column index      : {setting.GroupBy}");
                Console.WriteLine($"  SummaryBelowData (true)   : {setting.SummaryBelowData}");
                Console.WriteLine($"  IsOutline (should be false): {worksheet.IsOutlineShown}");

                // -----------------------------------------------------------------
                // 7. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "SubtotalFlatList.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
