// Title: C# Aspose.Cells example: Insert subtotal rows above each group by setting summary position to top
// Common Searches: Aspose.Cells C# add subtotal rows before each group | How to set summary position to top when using Worksheet.Cells.Subtotal in .NET | Insert subtotal rows above grouped data with Aspose.Cells for .NET | C# Aspose.Cells Subtotal method summaryBelowData false example | Create Excel file with top‑position subtotals using Aspose.Cells
// Tags: Aspose.Cells subtotal top position | Worksheet.Cells.Subtotal summaryBelowData false | C# group by column subtotal Excel | Excel workbook subtotal rows above groups | CellArea range subtotal Aspose.Cells example

using System;
using Aspose.Cells;

namespace SubtotalTopPositionDemo
{
    // The sample creates a new workbook, populates it with category, item, and amount data, defines the range A1:C9, and calls Worksheet.Cells.Subtotal with SummaryBelowData set to false so that subtotal rows are inserted above each category group. It then retrieves the SubtotalSetting to verify the configuration and saves the workbook as SubtotalTopPositionDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data
                // Header row
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Item");
                worksheet.Cells["C1"].PutValue("Amount");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Fruits", "Apple",  "120" },
                    { "Fruits", "Banana", "80"  },
                    { "Fruits", "Orange", "150" },
                    { "Vegetables", "Carrot", "60" },
                    { "Vegetables", "Tomato", "90" },
                    { "Vegetables", "Potato", "110" },
                    { "Beverages", "Tea", "70" },
                    { "Beverages", "Coffee", "130" }
                };

                int startRow = 1; // zero‑based index (row 2 in Excel)
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    worksheet.Cells[startRow + i, 0].PutValue(data[i, 0]); // Category
                    worksheet.Cells[startRow + i, 1].PutValue(data[i, 1]); // Item
                    worksheet.Cells[startRow + i, 2].PutValue(Convert.ToDouble(data[i, 2])); // Amount
                }

                // Define the cell area that contains the data (including header)
                CellArea area = CellArea.CreateCellArea("A1", "C9");

                // Apply subtotals:
                //   - Group by the first column (Category) -> index 0
                //   - Use SUM function for the Amount column (index 2)
                //   - Replace existing subtotals: false
                //   - Insert page breaks between groups: false
                //   - Summary rows placed *above* each group: false (top position)
                worksheet.Cells.Subtotal(
                    area,
                    0, // Group by column A (Category)
                    ConsolidationFunction.Sum,
                    new int[] { 2 }, // Subtotal on column C (Amount)
                    false, // Do not replace existing subtotals
                    false, // No page breaks
                    false  // SummaryBelowData = false => summary rows on top
                );

                // Retrieve the applied subtotal setting to verify the position
                SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(area);
                Console.WriteLine("Subtotal applied.");
                Console.WriteLine("GroupBy column index: " + setting.GroupBy);
                Console.WriteLine("SummaryBelowData (false means top): " + setting.SummaryBelowData);
                Console.WriteLine("TotalList (columns receiving subtotals): " + string.Join(",", setting.TotalList));

                // Save the workbook
                string outputPath = "SubtotalTopPositionDemo.xlsx";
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
