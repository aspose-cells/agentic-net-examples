// Title: Apply the built‑in PivotTableStyleMedium9 format to a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set PivotTableStyleMedium9 on a pivot table | how to enable auto‑formatting for pivot tables with Aspose.Cells | apply built‑in medium9 style to Aspose.Cells pivot table programmatically | C# example for changing pivot table style in Aspose.Cells workbook | Aspose.Cells .NET pivot table styling using built‑in themes
// Tags: PivotTableStyleMedium9 Aspose.Cells | auto‑format pivot table C# | pivot table style assignment .NET | Aspose.Cells pivot formatting example | programmatic pivot table styling

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableStyleDemo
{
    // Creates a workbook, populates sample data, adds a pivot table, enables auto‑formatting, assigns the built‑in PivotTableStyleMedium9 style, refreshes and calculates the pivot data, and saves the workbook as PivotTableStyleMedium9Demo.xlsx.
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
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years =   { 2020,   2020,       2020,   2020,   2021,   2021,       2021,   2021 };
                int[] amounts = { 50,    60,         70,     80,     90,     100,        110,    120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 2, 1].PutValue(years[i]);   // Column B
                    cells[i + 2, 2].PutValue(amounts[i]); // Column C
                }

                // -------------------------------------------------
                // Add a pivot table to the worksheet
                // -------------------------------------------------
                // Define the source range (including header row)
                string sourceRange = "=Sheet1!A1:C9";

                // Destination top‑left cell for the pivot table
                string destinationCell = "E3";

                // Add the pivot table and retrieve the object
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "FruitPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // -------------------------------------------------
                // Configure the pivot fields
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
                // Enable auto‑formatting (optional, but ensures the style is applied)
                pivot.IsAutoFormat = true;

                // Assign the specific built‑in style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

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
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
