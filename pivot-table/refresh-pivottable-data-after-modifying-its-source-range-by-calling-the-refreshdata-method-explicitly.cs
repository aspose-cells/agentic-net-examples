// Title: Refreshing an Aspose.Cells PivotTable after modifying its source range in C#
// Common Searches: Aspose.Cells C# refresh pivot table after updating source cells | how to use PivotTable.RefreshData to reflect source changes in Aspose.Cells | programmatic pivot table recalc after source range edit using Aspose.Cells | C# example of calling RefreshData and CalculateData on an Aspose.Cells pivot | pivot table not updating after source data change Aspose.Cells .NET | update Excel pivot values dynamically with Aspose.Cells in C#
// Tags: Aspose.Cells PivotTable.RefreshData | C# refresh pivot table source data | Aspose.Cells recalculate pivot after data edit | programmatic Excel pivot table refresh .NET | update pivot values using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotRefreshDemo
{
    // The sample creates a workbook, fills a source table, adds a pivot table, refreshes and calculates it, then modifies source cells, explicitly calls RefreshData and CalculateData to update the pivot, reads a result cell, and saves the workbook as an XLSX file.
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

                // Populate source data for the pivot table
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
                int[] years = { 2020, 2021, 2020, 2021, 2022, 2022 };
                double[] sales = { 1200, 1500, 800, 950, 1700, 1100 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // Define the source range for the pivot table
                string sourceRange = "A1:C7";

                // Add a pivot table to the worksheet
                int pivotIndex = sheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot table fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Apply a simple style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Initial calculation to populate the pivot table
                pivot.RefreshData();
                pivot.CalculateData();

                Console.WriteLine("Initial pivot table created.");

                // Modify the source data: change some sales values
                cells["C2"].PutValue(2000); // Previously 1200
                cells["C5"].PutValue(2500); // Previously 800
                cells["C7"].PutValue(3000); // Previously 1100

                // Explicitly refresh the pivot table data to reflect source changes
                pivot.RefreshData();

                // Recalculate the pivot table after refreshing data
                pivot.CalculateData();

                Console.WriteLine("Pivot table refreshed after source data modification.");

                // Output a sample pivot table value to verify the update
                // The pivot table's data area starts after the row/column headers; we can read a known cell.
                // In this example, the value for Category=Fruit, Year=2020 should be at cell E5.
                Cell resultCell = cells["E5"];
                Console.WriteLine($"Updated pivot value at E5: {resultCell.StringValue}");

                // Save the workbook to a file
                string outputPath = "PivotRefreshDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
