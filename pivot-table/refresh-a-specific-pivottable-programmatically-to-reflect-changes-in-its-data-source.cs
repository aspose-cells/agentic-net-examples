// Title: How to programmatically refresh a specific PivotTable after modifying its source data using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh a pivot table after changing source cells | Update pivot cache and recalculate pivot in Aspose.Cells .NET | Programmatically refresh a specific PivotTable in a workbook with Aspose.Cells | Use RefreshData and CalculateData to update PivotTable in Aspose.Cells C# | Retrieve PivotTable refresh date after data change with Aspose.Cells
// Tags: Aspose.Cells RefreshData method usage | Aspose.Cells PivotTable programmatic refresh | C# update pivot cache Aspose.Cells | Aspose.Cells calculate pivot after source change | Aspose.Cells .xlsx pivot table manipulation

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshPivotTableDemo
{
    // The example creates a workbook, populates source data, adds a PivotTable, applies a style, and performs an initial refresh and calculation. After modifying a source cell value, it calls RefreshData and CalculateData to update the PivotTable, saves both the original and refreshed files, prints key pivot values, and displays the PivotTable's last refresh date.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            string outputPath = "RefreshPivotTableDemo.xlsx";

            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Populate source data for the pivot table
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Sample rows
            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
            int[] years = { 2020, 2021, 2020, 2021, 2020, 2021 };
            double[] amounts = { 120, 150, 80, 95, 130, 110 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (A2)
                cells[$"A{row}"].PutValue(categories[i]);
                cells[$"B{row}"].PutValue(years[i]);
                cells[$"C{row}"].PutValue(amounts[i]);
            }

            // 3. Add a pivot table based on the data range A1:C7
            // Destination top‑left cell for the pivot table is E3
            int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure the pivot fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Apply a simple style (optional)
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // 4. Initial calculation and save
            pivot.RefreshData();          // Load data into the pivot cache
            pivot.CalculateData();        // Compute the pivot results
            workbook.Save(outputPath);
            Console.WriteLine($"Initial workbook saved to '{outputPath}'.");
            PrintPivotResult(cells, "Initial");

            // 5. Simulate a change in the source data
            // Increase the amount for the first Fruit entry (A2:C2) from 120 to 200
            cells["C2"].PutValue(200);
            Console.WriteLine("\nSource data modified: C2 value changed to 200.");

            // 6. Refresh the pivot table to reflect the updated source data
            // Option 1: Use RefreshData + CalculateData directly
            pivot.RefreshData();          // Re‑read the source range into the cache
            pivot.CalculateData();        // Re‑calculate the pivot results

            // Option 2 (alternative) – using PivotTableCalculateOption:
            // PivotTableCalculateOption options = new PivotTableCalculateOption { RefreshData = true };
            // pivot.CalculateData(options);

            // 7. Save the workbook after refresh
            string refreshedPath = "RefreshPivotTableDemo_Refreshed.xlsx";
            workbook.Save(refreshedPath);
            Console.WriteLine($"Workbook after refresh saved to '{refreshedPath}'.");
            PrintPivotResult(cells, "After Refresh");

            // 8. Display the last refresh date (metadata)
            Console.WriteLine($"\nPivot Table Refresh Date: {pivot.RefreshDate}");
        }

        static void PrintPivotResult(Cells cells, string stage)
        {
            // The pivot table starts at E3. The data area begins at the cell right after the row/column headers.
            // For this simple example we will read a few known cells.
            Console.WriteLine($"\n{stage} Pivot Table Values:");
            Console.WriteLine($"E3 (Header): {cells["E3"].StringValue}");
            Console.WriteLine($"F3 (2020 Total): {cells["F3"].StringValue}");
            Console.WriteLine($"G3 (2021 Total): {cells["G3"].StringValue}");
            Console.WriteLine($"E4 (Fruit Row Header): {cells["E4"].StringValue}");
            Console.WriteLine($"F4 (Fruit 2020): {cells["F4"].StringValue}");
            Console.WriteLine($"G4 (Fruit 2021): {cells["G4"].StringValue}");
            Console.WriteLine($"E5 (Vegetable Row Header): {cells["E5"].StringValue}");
            Console.WriteLine($"F5 (Vegetable 2020): {cells["F5"].StringValue}");
            Console.WriteLine($"G5 (Vegetable 2021): {cells["G5"].StringValue}");
        }
    }
}
