// Title: Set a pivot table data field to rank values smallest‑to‑largest with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# rank pivot table values smallest to largest | How to use ShowValuesSetting.CalculationType to rank pivot data ascending | C# example for configuring pivot table ranking order in Aspose.Cells | Set pivot table data field ranking to RankSmallestToLargest using Aspose.Cells API | Aspose.Cells .NET code to display pivot table rankings from smallest to largest
// Tags: Aspose.Cells pivot table ranking | ShowValuesSetting CalculationType C# | RankSmallestToLargest enum Aspose.Cells | pivot table data field display format | C# create pivot table Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotRankExample
{
    // The sample creates a workbook, adds sample data, builds a pivot table with 'Category' as rows and 'Quantity' as values, then sets the data field's ShowValuesSetting.CalculationType to PivotFieldDataDisplayFormat.RankSmallestToLargest to display rankings from smallest to largest, refreshes the pivot, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Item";
                cells["C1"].Value = "Quantity";

                // Data rows
                cells["A2"].Value = "Fruit";
                cells["B2"].Value = "Apple";
                cells["C2"].Value = 10;

                cells["A3"].Value = "Fruit";
                cells["B3"].Value = "Orange";
                cells["C3"].Value = 20;

                cells["A4"].Value = "Fruit";
                cells["B4"].Value = "Banana";
                cells["C4"].Value = 15;

                cells["A5"].Value = "Vegetable";
                cells["B5"].Value = "Carrot";
                cells["C5"].Value = 12;

                cells["A6"].Value = "Vegetable";
                cells["B6"].Value = "Broccoli";
                cells["C6"].Value = 8;

                // Define the source range for the pivot table
                string sourceRange = "A1:C6";

                // Add a pivot table to the worksheet
                // Destination top‑left cell is D2
                int pivotIndex = sheet.PivotTables.Add(sourceRange, "D2", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                // Data field: Quantity
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Retrieve the data field that was just added
                PivotField dataField = pivotTable.DataFields[0];

                // Configure the data field to display ranking from smallest to largest
                // This uses the ShowValuesSetting.CalculationType property with the enum value RankSmallestToLargest
                dataField.ShowValuesSetting.CalculationType = PivotFieldDataDisplayFormat.RankSmallestToLargest;

                // Refresh and calculate the pivot table to apply the new setting
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotRankSmallestToLargest.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created and saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
