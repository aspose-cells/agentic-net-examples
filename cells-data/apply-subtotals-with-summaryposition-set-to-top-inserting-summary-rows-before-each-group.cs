using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        worksheet.Name = "Data";

        // Enable outline view so that subtotals are visible
        worksheet.IsOutlineShown = true;

        // Populate sample data
        // Columns: Category (A), SubCategory (B), Amount (C)
        worksheet.Cells["A1"].PutValue("Category");
        worksheet.Cells["B1"].PutValue("SubCategory");
        worksheet.Cells["C1"].PutValue("Amount");

        string[,] categories = {
            { "Fruits", "Apple", "10" },
            { "Fruits", "Banana", "20" },
            { "Fruits", "Apple", "15" },
            { "Vegetables", "Carrot", "12" },
            { "Vegetables", "Broccoli", "18" },
            { "Vegetables", "Carrot", "7" }
        };

        int row = 2;
        for (int i = 0; i < categories.GetLength(0); i++)
        {
            worksheet.Cells[row, 0].PutValue(categories[i, 0]); // Category
            worksheet.Cells[row, 1].PutValue(categories[i, 1]); // SubCategory
            worksheet.Cells[row, 2].PutValue(Convert.ToDouble(categories[i, 2])); // Amount
            row++;
        }

        // Define the range that contains the data (including headers)
        CellArea dataArea = CellArea.CreateCellArea("A1", $"C{row - 1}");

        // Apply subtotals:
        // - Group by the first column (Category) -> index 0
        // - Use Sum function for the Amount column (index 2)
        // - Replace existing subtotals if any (true)
        // - Do not insert page breaks (false)
        // - Insert summary rows *above* each group (summaryBelowData = false)
        worksheet.Cells.Subtotal(
            dataArea,
            0,                                 // Group by column A (Category)
            ConsolidationFunction.Sum,         // Sum function
            new int[] { 2 },                   // Subtotal on column C (Amount)
            true,                              // Replace existing subtotals
            false,                             // No page breaks
            false);                            // Summary rows above (top)

        // Retrieve the subtotal setting to verify the configuration
        SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(dataArea);
        Console.WriteLine("Subtotal applied:");
        Console.WriteLine($"  GroupBy column index : {setting.GroupBy}");
        Console.WriteLine($"  SummaryBelowData    : {setting.SummaryBelowData}");
        Console.WriteLine($"  TotalList (columns) : {string.Join(",", setting.TotalList)}");

        // Save the workbook
        string outputPath = "SubtotalsTop.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to '{outputPath}'.");
    }
}