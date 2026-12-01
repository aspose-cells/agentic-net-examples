// Title: Insert subtotal rows above each group in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add subtotal rows above grouped data | how to place Excel subtotal summary rows on top with Aspose.Cells | C# Subtotal method summaryBelowData false example | group by column and sum multiple columns using Aspose.Cells Subtotal | retrieve subtotal settings after applying top summary in Aspose.Cells | save workbook with top-positioned subtotals using Aspose.Cells .NET
// Tags: subtotal method summaryBelowData false Aspose.Cells | group by column subtotal C# Aspose.Cells | sum multiple columns subtotal Aspose.Cells | top positioned subtotal rows Excel Aspose.Cells | retrieve subtotal setting worksheet Aspose.Cells | save workbook with subtotals Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace SubtotalTopExample
{
    // Demonstrates creating a workbook, populating it with sample data, and using Worksheet.Cells.Subtotal with summaryBelowData set to false to insert subtotal rows above each category group, then retrieving the SubtotalSetting and saving the result as an XLSX file.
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
                // Header row
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Item");
                worksheet.Cells["C1"].PutValue("Quantity");
                worksheet.Cells["D1"].PutValue("Price");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Fruits", "Apple",  "10", "0.5" },
                    { "Fruits", "Banana", "15", "0.3" },
                    { "Fruits", "Orange", "12", "0.4" },
                    { "Vegetables", "Carrot", "20", "0.2" },
                    { "Vegetables", "Tomato", "18", "0.25" },
                    { "Vegetables", "Potato", "25", "0.15" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    worksheet.Cells[row, 0].PutValue(data[i, 0]); // Category
                    worksheet.Cells[row, 1].PutValue(data[i, 1]); // Item
                    worksheet.Cells[row, 2].PutValue(int.Parse(data[i, 2])); // Quantity
                    worksheet.Cells[row, 3].PutValue(double.Parse(data[i, 3])); // Price
                }

                // Define the range that contains the data (including header)
                CellArea area = CellArea.CreateCellArea("A1", "D7");

                // Apply subtotals:
                // - Group by the first column (Category) -> index 0
                // - Use Sum function for the numeric columns (Quantity and Price) -> indexes 2 and 3
                // - Replace existing subtotals: false (add new)
                // - Insert page breaks between groups: false (not needed for this demo)
                // - SummaryBelowData: false (place summary rows *above* each group, i.e., at the top)
                worksheet.Cells.Subtotal(
                    area,
                    0, // Group by column A (Category)
                    ConsolidationFunction.Sum,
                    new int[] { 2, 3 }, // Subtotal on Quantity and Price columns
                    false, // Do not replace existing subtotals
                    false, // No page breaks
                    false  // Summary rows on top (above each group)
                );

                // Retrieve the subtotal setting to verify the summary position
                SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(area);
                Console.WriteLine("Subtotal applied.");
                Console.WriteLine("GroupBy column index: " + setting.GroupBy);
                Console.WriteLine("SummaryBelowData (should be False for top summary): " + setting.SummaryBelowData);
                Console.WriteLine("Total columns: " + string.Join(", ", setting.TotalList));

                // Save the workbook
                string outputPath = "SubtotalTopResult.xlsx";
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
