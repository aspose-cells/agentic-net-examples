// Title: How to enable drill‑through (drill‑down) for an Aspose.Cells PivotTable in C#
// Common Searches: Aspose.Cells C# enable drilldown on pivot table example | set EnableDrilldown property for PivotTable using Aspose.Cells | C# code to add drill‑through capability to Aspose.Cells pivot table | Aspose.Cells pivot table drill‑through option true tutorial | how to activate drill‑down for pivot tables in Aspose.Cells workbook
// Tags: EnableDrilldown property Aspose.Cells | pivot table drill‑through C# Aspose.Cells | Aspose.Cells pivot cache refresh | PivotTableStyleType usage Aspose.Cells | add pivot table with drilldown Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnableDrillThroughDemo
{
    // The sample creates a workbook, populates it with sales data, adds a PivotTable, assigns row, column, data, and page fields, enables drill‑through by setting EnableDrilldown to true, refreshes the pivot cache, calculates the data, applies a medium style, and saves the file as EnableDrillThroughDemo.xlsx.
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
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("SubCategory");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
                string[] subCategories = { "Apple", "Banana", "Carrot", "Broccoli", "Orange", "Spinach" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
                double[] sales = { 1200, 850, 430, 560, 950, 300 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(subCategories[i]);
                    cells[$"C{row}"].PutValue(years[i]);
                    cells[$"D{row}"].PutValue(sales[i]);
                }

                // Define the source range for the pivot table
                string sourceRange = "=Sheet1!A1:D7";

                // Create pivot table options (default options are sufficient here)
                PivotTableCreateOptions options = new PivotTableCreateOptions();

                // Add a pivot table at cell F3 (row index 2, column index 5) and obtain the PivotTable object directly
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, 2, 5, options);

                // Configure pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.AddFieldToArea(PivotFieldType.Page, "SubCategory");

                // Enable drill‑through (drill‑down) functionality
                pivot.EnableDrilldown = true;

                // Refresh the pivot cache and calculate data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Apply a visual style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Save the workbook
                string outputPath = "EnableDrillThroughDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"EnableDrilldown property is set to: {pivot.EnableDrilldown}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
