using System;
using Aspose.Cells;

namespace SubtotalFlatListDemo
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
                worksheet.Name = "Data";

                // Populate sample data
                // Header
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Amount");

                // Data rows
                string[] categories = { "A", "A", "B", "B", "C", "C", "C" };
                double[] amounts = { 100, 150, 200, 250, 300, 350, 400 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    worksheet.Cells[row, 0].PutValue(categories[i]); // Column A
                    worksheet.Cells[row, 1].PutValue(amounts[i]);   // Column B
                }

                // Define the cell area that contains the data (including header)
                CellArea area = CellArea.CreateCellArea("A1", $"B{categories.Length + 1}");

                // Apply subtotals:
                //   group by column 0 (Category)
                //   use Sum function on column 1 (Amount)
                //   replace existing subtotals = true
                //   insert page breaks = false
                //   place summary rows below data = true (standard behavior)
                worksheet.Cells.Subtotal(
                    area,
                    0,                                 // Group by first column (Category)
                    ConsolidationFunction.Sum,         // Sum the Amount column
                    new int[] { 1 },                   // Apply subtotal to second column (Amount)
                    true,                              // Replace existing subtotals
                    false,                             // Do not insert page breaks
                    true                               // Summary rows below data
                );

                // Disable outline display to produce a flat list of summary rows
                worksheet.IsOutlineShown = false;

                // Optional: Verify the subtotal setting
                SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(area);
                Console.WriteLine("Subtotal applied:");
                Console.WriteLine($"  GroupBy column index : {setting.GroupBy}");
                Console.WriteLine($"  SummaryBelowData    : {setting.SummaryBelowData}");
                Console.WriteLine($"  Outline shown       : {worksheet.IsOutlineShown}");

                // Save the workbook
                string outputPath = "SubtotalFlatList.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}