// Title: Setting ShowValuesSetting.CalculationType to RankLargestToSmallest for every data field in an Aspose.Cells pivot table (C#)
// Common Searches: Aspose.Cells C# set ShowValuesSetting calculation type to RankLargestToSmallest for each pivot data field | Apply ranking (largest to smallest) to all data fields in an Aspose.Cells pivot table using .NET | Iterate over pivot table data fields to change ShowValuesSetting in Aspose.Cells | How to uniformly configure ShowValuesSetting.CalculationType in a C# Aspose.Cells pivot | Rank data values descending in an Aspose.Cells pivot table programmatically
// Tags: ShowValuesSetting.RankLargestToSmallest Aspose.Cells | pivot table data field ranking Aspose.Cells .NET | apply uniform ShowValuesSetting to pivot fields C# | programmatic ranking of pivot data fields Aspose.Cells | C# Aspose.Cells set calculation type for all data fields

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowValuesSettingDemo
{
    // The example creates a workbook, populates it with sample sales data, adds a pivot table, and then loops through each data field to set its ShowValuesSetting.CalculationType to RankLargestToSmallest. After recalculating the pivot, the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                // Header row
                cells["A1"].Value = "Region";
                cells["B1"].Value = "Product";
                cells["C1"].Value = "SalesQ1";
                cells["D1"].Value = "SalesQ2";

                // Data rows
                string[] regions = { "North", "South", "East", "West" };
                string[] products = { "Apple", "Banana", "Cherry" };
                int row = 1;
                var rand = new Random();

                for (int i = 0; i < 20; i++)
                {
                    cells[row, 0].Value = regions[rand.Next(regions.Length)];
                    cells[row, 1].Value = products[rand.Next(products.Length)];
                    cells[row, 2].Value = rand.Next(100, 1000); // SalesQ1
                    cells[row, 3].Value = rand.Next(100, 1000); // SalesQ2
                    row++;
                }

                // Add a pivot table covering the data range
                // Use A1:D21 as the source (including header)
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:D21", "F3", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Region
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");
                // Column field: Product
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Product");
                // Data fields: SalesQ1 and SalesQ2
                pivotTable.AddFieldToArea(PivotFieldType.Data, "SalesQ1");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "SalesQ2");

                // Uniformly set ShowValuesSetting.CalculationType to RankLargestToSmallest
                // for all data fields in the pivot table
                foreach (PivotField dataField in pivotTable.DataFields)
                {
                    // Access the ShowValuesSetting of the data field
                    PivotShowValuesSetting showValues = dataField.ShowValuesSetting;

                    // Set the calculation type to RankLargestToSmallest
                    showValues.CalculationType = PivotFieldDataDisplayFormat.RankLargestToSmallest;
                }

                // Recalculate the pivot table to apply the new settings
                pivotTable.CalculateData();

                // Save the workbook
                string outputPath = "ShowValuesSetting_RankLargestToSmallest.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
