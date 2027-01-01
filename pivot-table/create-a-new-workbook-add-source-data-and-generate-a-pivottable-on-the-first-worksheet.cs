// Title: Generate a PivotTable from sample data in a new workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create workbook and add a pivot table with row and column fields | how to add source data and build a pivot table programmatically with Aspose.Cells | C# example for creating a PivotTable on the same worksheet using Aspose.Cells | apply built‑in pivot table style and refresh data in Aspose.Cells C# | sample code to save a workbook as PivotTableDemo.xlsx with a pivot table
// Tags: Aspose.Cells create workbook C# | Aspose.Cells add pivot table programmatically | Aspose.Cells set pivot table row field | Aspose.Cells set pivot table column field | Aspose.Cells set pivot table data field | Aspose.Cells apply pivot table style | Aspose.Cells refresh and calculate pivot data | Aspose.Cells save workbook as xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a new Workbook, fills cells A1:C9 with headers and sample fruit, year, and amount data, defines the source range, adds a PivotTable at E5 named "FruitYearPivot", assigns "Fruit" to rows, "Year" to columns, and "Amount" to data, applies a medium built‑in style, refreshes and calculates the pivot, and saves the file as PivotTableDemo.xlsx.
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

            // -------------------------------------------------
            // 1. Add source data (headers + sample rows)
            // -------------------------------------------------
            // Headers
            cells["A1"].Value = "Fruit";
            cells["B1"].Value = "Year";
            cells["C1"].Value = "Amount";

            // Sample data
            string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry" };
            int[] years   = { 2020, 2020, 2020, 2020, 2021, 2021, 2021, 2021 };
            int[] amounts = { 50,   60,    70,    80,    90,   100,   110,   120 };

            for (int i = 0; i < fruits.Length; i++)
            {
                cells[i + 2, 0].Value = fruits[i];   // Column A
                cells[i + 2, 1].Value = years[i];    // Column B
                cells[i + 2, 2].Value = amounts[i];  // Column C
            }

            // -------------------------------------------------
            // 2. Create a PivotTable on the same worksheet
            // -------------------------------------------------
            // Define the source data range (including headers)
            string sourceRange = "=Sheet1!A1:C9";

            // Add a new PivotTable; it will be placed starting at cell E5
            PivotTableCollection pivotTables = sheet.PivotTables;
            int pivotIndex = pivotTables.Add(sourceRange, "E5", "FruitYearPivot");
            PivotTable pivot = pivotTables[pivotIndex];

            // Add fields to the PivotTable areas
            pivot.AddFieldToArea(PivotFieldType.Row,    "Fruit");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data,   "Amount");

            // Apply a built‑in style for better visual appearance
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

            // Refresh the data source and calculate the results
            pivot.RefreshData();
            pivot.CalculateData();

            // -------------------------------------------------
            // 3. Save the workbook
            // -------------------------------------------------
            string outputFile = "PivotTableDemo.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Any exception will be written to the error stream
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
