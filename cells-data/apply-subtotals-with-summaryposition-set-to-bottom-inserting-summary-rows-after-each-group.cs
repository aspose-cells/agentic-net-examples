using System;
using Aspose.Cells;

namespace SubtotalExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            string outputPath = "SubtotalBottomPosition.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate sample data
            // Header row
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Item");
            sheet.Cells["C1"].PutValue("Quantity");
            sheet.Cells["D1"].PutValue("Price");

            // Data rows
            string[,] data = new string[,]
            {
                { "Fruits", "Apple",  "10", "0.5" },
                { "Fruits", "Banana", "15", "0.3" },
                { "Fruits", "Orange", "12", "0.4" },
                { "Vegetables", "Carrot", "20", "0.2" },
                { "Vegetables", "Tomato", "18", "0.25" },
                { "Vegetables", "Potato", "25", "0.15" },
                { "Beverages", "Tea", "30", "1.0" },
                { "Beverages", "Coffee", "22", "1.2" }
            };

            int startRow = 1; // zero‑based index (row 2 in Excel)
            for (int i = 0; i < data.GetLength(0); i++)
            {
                for (int j = 0; j < data.GetLength(1); j++)
                {
                    sheet.Cells[startRow + i, j].PutValue(data[i, j]);
                }
            }

            // Define the cell area that contains the data (including header)
            CellArea area = CellArea.CreateCellArea("A1", "D9");

            // Apply subtotals:
            //   - Group by the first column (Category) -> index 0
            //   - Use SUM for the Quantity (column C) and Price (column D)
            //   - Replace existing subtotals: false
            //   - Insert page breaks between groups: false
            //   - Place summary rows below each group: true (bottom)
            int groupByColumn = 0; // Category column
            ConsolidationFunction function = ConsolidationFunction.Sum;
            int[] totalList = new int[] { 2, 3 }; // Quantity (C) and Price (D) columns (zero‑based)
            bool replaceExisting = false;
            bool insertPageBreaks = false;
            bool summaryBelowData = true; // Bottom position

            sheet.Cells.Subtotal(
                area,
                groupByColumn,
                function,
                totalList,
                replaceExisting,
                insertPageBreaks,
                summaryBelowData);

            // Enable outline view so that the summary rows are visible as collapsible groups
            sheet.IsOutlineShown = true;

            // Verify the applied setting (optional)
            SubtotalSetting setting = sheet.Cells.RetrieveSubtotalSetting(area);
            Console.WriteLine("Subtotal applied. SummaryBelowData = " + setting.SummaryBelowData);
            Console.WriteLine("GroupBy column index = " + setting.GroupBy);
            Console.WriteLine("Total columns = " + string.Join(",", setting.TotalList));

            // Save the workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully to " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}