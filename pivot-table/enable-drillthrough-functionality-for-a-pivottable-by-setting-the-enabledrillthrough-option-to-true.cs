// Title: How to enable drill‑through for a PivotTable in Aspose.Cells using C# (EnableDrilldown = true)
// Common Searches: Aspose.Cells C# enable drill through on pivot table double click | set EnableDrilldown property for PivotTable in Aspose.Cells .NET | C# example of activating drill‑down in Excel pivot using Aspose.Cells | how to view source rows from a pivot table with Aspose.Cells | Aspose.Cells pivot table drill‑through option code sample
// Tags: Aspose.Cells PivotTable EnableDrilldown | C# enable pivot drill‑through Aspose.Cells | Excel pivot double‑click source rows Aspose.Cells | Aspose.Cells create pivot from range | Aspose.Cells refresh pivot cache

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnableDrillThroughDemo
{
    // The sample creates a workbook, populates it with sales data, adds a PivotTable based on range A1:D9, enables drill‑through by setting EnableDrilldown to true, refreshes and calculates the pivot, and saves the result as EnableDrillThroughDemo.xlsx.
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

                // Populate sample data for the pivot table
                cells["A1"].Value = "Category";
                cells["B1"].Value = "SubCategory";
                cells["C1"].Value = "Year";
                cells["D1"].Value = "Sales";

                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "2020", "1200" },
                    { "Fruit", "Apple",  "2021", "1300" },
                    { "Fruit", "Banana", "2020", "800"  },
                    { "Fruit", "Banana", "2021", "950"  },
                    { "Vegetable", "Carrot", "2020", "500" },
                    { "Vegetable", "Carrot", "2021", "550" },
                    { "Vegetable", "Tomato", "2020", "700" },
                    { "Vegetable", "Tomato", "2021", "720" }
                };

                int startRow = 1; // zero‑based index (row 2 in Excel)
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        cells[startRow + i, j].Value = data[i, j];
                    }
                }

                // Add a PivotTable using the supported overload
                // Source range: A1:D9, Destination cell: F3, Table name: PivotTable1
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:D9", "F3", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Enable drill‑down (double‑click to see source rows)
                pivot.EnableDrilldown = true;

                // Refresh the cache and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "EnableDrillThroughDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"EnableDrilldown property is set to: {pivot.EnableDrilldown}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
