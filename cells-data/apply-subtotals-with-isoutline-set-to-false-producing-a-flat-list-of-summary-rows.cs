// Title: Generate a flat list of sum subtotal rows by disabling outline in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide outline after applying subtotal to get flat summary rows | How to create sum subtotals by category and display them as a flat list using Aspose.Cells | Retrieve SubtotalSetting properties after using Worksheet.Cells.Subtotal in .NET | Disable worksheet outline to show only subtotal rows in an Excel file with Aspose.Cells | Apply subtotal with summary below data and produce a non‑hierarchical list in C#
// Tags: worksheet.cells.subtotal sum Aspose.Cells | flat subtotal rows Aspose.Cells | disable outline worksheet Aspose.Cells | subtotalsetting retrieval Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace SubtotalFlatListDemo
{
    // The example creates a workbook, fills it with Category and Amount data, applies a sum subtotal grouped by the Category column with summary rows placed below each group, turns off the worksheet outline to present the subtotals as a flat list, retrieves the SubtotalSetting for verification, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Data";

            // Populate sample data
            // Header
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Amount");

            // Data rows
            string[] categories = { "A", "A", "A", "B", "B", "C", "C", "C", "C" };
            double[] amounts = { 100, 150, 200, 80, 120, 50, 60, 70, 90 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2
                worksheet.Cells[row, 0].PutValue(categories[i]); // Column A
                worksheet.Cells[row, 1].PutValue(amounts[i]);   // Column B
            }

            // Define the range that contains the data (including header)
            CellArea dataArea = CellArea.CreateCellArea("A1", $"B{categories.Length + 1}");

            // Apply subtotals:
            //   - Group by the first column (Category) -> groupBy = 0
            //   - Use Sum function for the second column (Amount)
            //   - TotalList contains the index of the column to subtotal (1 for Amount)
            //   - replace = true (replace existing subtotals if any)
            //   - pageBreaks = false (no page breaks)
            //   - summaryBelowData = true (place summary rows below each group)
            worksheet.Cells.Subtotal(
                dataArea,
                0,                                 // group by column A
                ConsolidationFunction.Sum,         // sum the values
                new int[] { 1 },                   // subtotal column B
                true,                              // replace existing subtotals
                false,                             // no page breaks
                true                               // summary rows below data
            );

            // Hide the outline so that the result appears as a flat list of summary rows
            worksheet.IsOutlineShown = false;

            // Optional: Retrieve the subtotal setting to verify properties
            SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(dataArea);
            Console.WriteLine("Subtotal applied:");
            Console.WriteLine($"  GroupBy column index : {setting.GroupBy}");
            Console.WriteLine($"  SummaryBelowData    : {setting.SummaryBelowData}");
            Console.WriteLine($"  TotalList (columns) : {string.Join(",", setting.TotalList)}");

            // Save the workbook
            string outputPath = "SubtotalsFlatList.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
