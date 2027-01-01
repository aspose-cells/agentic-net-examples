// Title: Remove a data field from an Aspose.Cells PivotTable in C# using DataFields.RemoveAt
// Common Searches: Aspose.Cells C# remove a specific data field from a pivot table by index | How to delete the Quantity data field from a pivot table using Aspose.Cells | C# example for DataFields.RemoveAt on an Aspose.Cells pivot table | Refresh and recalculate an Aspose.Cells pivot table after removing a data field | Remove second data field from a pivot table and save the workbook with Aspose.Cells
// Tags: Aspose.Cells pivot table remove data field | C# DataFields.RemoveAt pivot table | Aspose.Cells refresh pivot after field removal | remove pivot data field by index C# | Aspose.Cells data field manipulation in pivot tables

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, populates it with sales data, adds a pivot table with Sales and Quantity data fields, removes the Quantity field using DataFields.RemoveAt(1), refreshes and recalculates the pivot, and saves the result as PivotTable_RemoveDataField.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data
            // Header row
            cells["A1"].Value = "Category";
            cells["B1"].Value = "Region";
            cells["C1"].Value = "Sales";
            cells["D1"].Value = "Quantity";

            // Data rows
            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
            string[] regions = { "North", "South", "North", "South", "East", "West" };
            double[] sales = { 1200, 1500, 800, 950, 1100, 700 };
            int[] qty = { 30, 45, 20, 25, 35, 15 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2
                cells[$"A{row}"].Value = categories[i];
                cells[$"B{row}"].Value = regions[i];
                cells[$"C{row}"].Value = sales[i];
                cells[$"D{row}"].Value = qty[i];
            }

            // Add a pivot table covering the data range A1:D7
            int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:D7", "F3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
            pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

            // Display initial data fields
            Console.WriteLine($"Initial DataFields count: {pivot.DataFields.Count}");
            for (int i = 0; i < pivot.DataFields.Count; i++)
            {
                Console.WriteLine($"DataField[{i}] Name: {pivot.DataFields[i].Name}");
            }

            // Remove the second data field (Quantity) using RemoveAt
            int removeIndex = 1; // zero‑based index
            pivot.DataFields.RemoveAt(removeIndex);
            Console.WriteLine($"Removed DataField at index {removeIndex}.");

            // Verify removal
            Console.WriteLine($"DataFields count after removal: {pivot.DataFields.Count}");
            if (pivot.DataFields.Count > 0)
            {
                Console.WriteLine($"Remaining DataField Name: {pivot.DataFields[0].Name}");
            }

            // Refresh and calculate the pivot table after modification
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotTable_RemoveDataField.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
