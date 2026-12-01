// Title: Generate a PivotTable in a new workbook with source data using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create pivot table from range A1:C9 on first worksheet | how to add row, column, and data fields to a pivot table with Aspose.Cells .NET | set built‑in pivot table style and refresh data programmatically using Aspose.Cells C# | define source data range for a pivot table in Aspose.Cells C# example | save workbook after creating a pivot table with Aspose.Cells in C#
// Tags: create pivot table Aspose.Cells C# | populate source range Aspose.Cells worksheet | add row and column fields to Aspose.Cells pivot | apply built‑in pivot table style Aspose.Cells | refresh and calculate pivot data Aspose.Cells | save workbook as .xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The sample creates a new Workbook, fills cells A1:C9 with fruit, year, and amount data, defines the source range, adds a PivotTable named "FruitYearPivot" at cell A12 on the first worksheet, assigns fruit as a row field, year as a column field, and amount as a data field, applies a built‑in medium style, optionally renames the row field, refreshes and calculates the pivot data, and saves the file as PivotTableDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Optional: set license if you have one
                // var license = new Aspose.Cells.License();
                // license.SetLicense("Aspose.Cells.lic");

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate source data (A1:C9)
                // Header row
                cells["A1"].Value = "fruit";
                cells["B1"].Value = "year";
                cells["C1"].Value = "amount";

                // Data rows
                string[] fruits = { "grape", "blueberry", "kiwi", "cherry", "grape", "blueberry", "kiwi", "cherry" };
                int[] years =   { 2020,   2020,       2020,   2020,   2021,   2021,       2021,   2021 };
                int[] amounts = { 50,    60,         70,     80,     90,     100,        110,    120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].Value = fruits[i];
                    cells[$"B{row}"].Value = years[i];
                    cells[$"C{row}"].Value = amounts[i];
                }

                // Define the source data range for the pivot table
                // The range string must include the worksheet name (Sheet1) and the absolute range
                string sourceDataRange = $"=Sheet1!A1:C{fruits.Length + 1}";

                // Destination cell for the pivot table (top-left corner)
                string destinationCell = "A12";

                // Name of the pivot table
                string pivotTableName = "FruitYearPivot";

                // Add a new pivot table to the worksheet
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceDataRange, destinationCell, pivotTableName);
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                // Row field: fruit
                // Column field: year
                // Data field: amount (summarized)
                pivot.AddFieldToArea(PivotFieldType.Row, "fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "year");
                pivot.AddFieldToArea(PivotFieldType.Data, "amount");

                // Apply a built‑in style to the pivot table
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Optional: customize the row field's display name
                if (pivot.RowFields.Count > 0)
                {
                    PivotField rowField = pivot.RowFields[0];
                    rowField.DisplayName = "Fruit Category";
                }

                // Refresh and calculate the pivot table data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTableDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pivot table created and workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
