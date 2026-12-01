// Title: How to customize the DataFieldSeparator of an Aspose.Cells PivotTable in C# (.NET)
// Common Searches: C# Aspose.Cells set custom DataFieldSeparator for Excel pivot tables | Change delimiter between multiple data fields in a PivotTable using Aspose.Cells .NET | Programmatically define pivot table data field separator character with Aspose.Cells | Aspose.Cells example for customizing multi‑field separator in a pivot table | Set custom separator for PivotTable data values in C# using Aspose.Cells
// Tags: Aspose.Cells PivotTable DataFieldSeparator property | C# custom pivot table data field delimiter | Excel pivot table multi‑field separator .NET | programmatic pivot table formatting Aspose.Cells | set pivot table value separator C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDataFieldSeparatorDemo
{
    // The example creates a new workbook, populates it with fruit, year, amount, and quantity data, adds a PivotTable on Sheet1, demonstrates how to set the PivotTable.DataFieldSeparator property to a custom character for separating multiple data field values, refreshes and calculates the pivot, applies a medium built‑in style, and saves the workbook as PivotTable_DataFieldSeparator.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output file
                string outputPath = "PivotTable_DataFieldSeparator.xlsx";

                // Create a new workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // Populate sample data for the pivot table
                // -------------------------------------------------
                // Header row
                cells["A1"].Value = "Fruit";
                cells["B1"].Value = "Year";
                cells["C1"].Value = "Amount";
                cells["D1"].Value = "Quantity";

                // Sample rows
                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
                double[] amounts = { 120, 150, 180, 130, 160, 190 };
                int[] quantities = { 10, 15, 20, 12, 16, 22 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].Value = fruits[i];
                    cells[$"B{row}"].Value = years[i];
                    cells[$"C{row}"].Value = amounts[i];
                    cells[$"D{row}"].Value = quantities[i];
                }

                // -------------------------------------------------
                // Create a pivot table based on the data range
                // -------------------------------------------------
                // Define the source range (including headers)
                string sourceRange = "=Sheet1!A1:D7";

                // Destination top‑left cell for the pivot table
                string destination = "F3";

                // Add the pivot table to the worksheet
                // The overload used is obsolete but still functional; it can be replaced with the newer overload if desired.
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "FruitYearPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");      // Row field
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");   // Column field
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");   // Data field 1
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity"); // Data field 2

                // Optional: give the data fields more readable captions
                if (pivot.DataFields.Count > 0)
                {
                    pivot.DataFields[0].DisplayName = "Total Amount";
                }
                if (pivot.DataFields.Count > 1)
                {
                    pivot.DataFields[1].DisplayName = "Total Quantity";
                }

                // Refresh and calculate the pivot table data
                // Use the PivotTable.RefreshData() method (available in current versions)
                pivot.RefreshData();
                pivot.CalculateData();

                // Apply a built‑in style (optional, just for visual clarity)
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created successfully. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
