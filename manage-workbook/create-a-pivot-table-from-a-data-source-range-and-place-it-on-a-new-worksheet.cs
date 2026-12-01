// Title: Create a pivot table from a worksheet range and place it on a new sheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells create pivot table from a range and set destination cell on another worksheet | Aspose.Cells add pivot table to a new worksheet programmatically in .NET | Example code for configuring row, column, and data fields in an Aspose.Cells pivot table | How to apply a built‑in style and refresh data for an Aspose.Cells pivot table | Generate an Excel pivot report with Aspose.Cells using a source data range
// Tags: create pivot table from range Aspose.Cells | insert pivot table on another sheet Aspose.Cells | set pivot row column data fields C# | apply built‑in pivot style Aspose.Cells | refresh calculate pivot data Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The sample program builds a workbook, fills a worksheet with fruit sales data, adds a second worksheet, defines the source range, inserts a pivot table named 'SalesPivot' at cell A3, configures row (Fruit), column (Year) and data (Amount) fields, applies a built‑in style, refreshes and calculates the pivot, and saves the result as PivotTableDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "Data";

                // Populate sample data in the source worksheet
                // Header row
                sourceSheet.Cells["A1"].Value = "Fruit";
                sourceSheet.Cells["B1"].Value = "Year";
                sourceSheet.Cells["C1"].Value = "Amount";

                // Data rows
                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years =   { 2020,   2020,   2020,   2021,   2021,   2021,   2022,   2022,   2022 };
                int[] amounts = { 50,    60,    70,    80,    90,    100,   110,    120,    130 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 1; // Data starts at row 2 (index 1)
                    sourceSheet.Cells[row, 0].Value = fruits[i];
                    sourceSheet.Cells[row, 1].Value = years[i];
                    sourceSheet.Cells[row, 2].Value = amounts[i];
                }

                // Add a new worksheet that will host the pivot table
                Worksheet pivotSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                pivotSheet.Name = "PivotReport";

                // Define the source data range in A1:C10 (including header)
                string sourceDataRange = $"=Data!A1:C{fruits.Length + 1}";

                // Destination cell for the pivot table in the new worksheet
                string destinationCell = "A3";

                // Add the pivot table to the pivot sheet
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceDataRange, destinationCell, "SalesPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Configure the pivot table fields
                // Row field: Fruit
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                // Column field: Year
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                // Data field: Amount (default aggregation is Sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a built‑in style to the pivot table
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh and calculate the pivot data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook to a file in the executable's directory
                string outputPath = "PivotTableDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pivot table created successfully and saved to '{outputPath}'.");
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
