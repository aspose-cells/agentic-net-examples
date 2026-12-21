// Title: Apply the built‑in PivotTableStyleMedium9 to a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set PivotTableStyleMedium9 on a pivot table | how to use PivotTableStyleType enum to format a pivot table in .NET | example of auto‑formatting pivot tables with Aspose.Cells | apply built‑in pivot table style and save as XLSX using Aspose.Cells | C# code to refresh and calculate styled pivot table in Aspose.Cells
// Tags: PivotTableStyleMedium9 Aspose.Cells | pivot table styling with PivotTableStyleType | auto format pivot table C# | save styled pivot workbook XLSX | refresh calculate pivot Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableStyleDemo
{
    // The example creates a workbook, populates sample data, adds a pivot table, assigns row, column, and data fields, then sets the built‑in PivotTableStyleMedium9 via the PivotTableStyleType property, enables auto‑formatting, refreshes and calculates the pivot, and finally saves the styled workbook as an XLSX file.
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

                // -------------------------------------------------
                // Populate sample data for the pivot table
                // -------------------------------------------------
                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                int[] years = { 2020, 2020, 2021, 2021, 2022, 2022 };
                int[] amounts = { 120, 150, 130, 160, 140, 170 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(fruits[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amounts[i]);
                }

                // -------------------------------------------------
                // Add a pivot table to the worksheet
                // -------------------------------------------------
                // Define the source range (including headers)
                string sourceRange = "=Sheet1!A1:C7";

                // Destination cell where the pivot table will be placed
                string destinationCell = "E3";

                // Add the pivot table and retrieve the created object
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "FruitYearPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // -------------------------------------------------
                // Configure the pivot table fields
                // -------------------------------------------------
                // Row field: Fruit
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");

                // Column field: Year
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");

                // Data field: Amount (default aggregation is Sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // -------------------------------------------------
                // Apply the built‑in style PivotTableStyleMedium9
                // -------------------------------------------------
                // The PivotTableStyleType enum contains all built‑in styles.
                // Setting this property automatically applies the style to the whole pivot table.
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Optionally enable auto‑formatting (not required for the style itself)
                pivot.IsAutoFormat = true;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "PivotTableStyleMedium9Demo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no hidden failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
