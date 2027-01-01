// Title: How to enumerate pivot table base fields and print their display names with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells enumerate pivot table base fields and get display names | list all pivot fields in a workbook using Aspose.Cells for .NET | retrieve pivot field display name when DisplayName is empty Aspose.Cells C# | iterate over PivotTable.BaseFields collection in Aspose.Cells example | how to output pivot field names to console with Aspose.Cells
// Tags: Aspose.Cells list pivot base fields | C# retrieve pivot field display name | Aspose.Cells pivot table field iteration | Console output pivot field names C# | Aspose.Cells create pivot table example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills it with sample data, adds a pivot table, configures row, column, and data fields, refreshes and calculates the pivot, then iterates over the PivotTable.BaseFields collection to write each field's DisplayName (or Name) to the console, and finally saves the file as PivotFieldsDemo.xlsx.
class Program
{
    static void Main(string[] args)
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data
        cells["A1"].PutValue("Fruit");
        cells["B1"].PutValue("Year");
        cells["C1"].PutValue("Amount");

        string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
        int[] years =   { 2020,   2020,   2021,   2021,   2022,   2022 };
        int[] amounts = { 50,    60,    70,    80,    90,    100 };

        for (int i = 0; i < fruits.Length; i++)
        {
            cells[i + 2, 0].PutValue(fruits[i]);   // Column A
            cells[i + 2, 1].PutValue(years[i]);    // Column B
            cells[i + 2, 2].PutValue(amounts[i]);  // Column C
        }

        // Add a pivot table based on the data range
        PivotTableCollection pivots = sheet.PivotTables;
        int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "DemoPivot");
        PivotTable pivot = pivots[pivotIndex];

        // Configure the pivot table fields
        pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
        pivot.AddFieldToArea(PivotFieldType.Column, "Year");
        pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

        // Refresh and calculate the pivot data
        pivot.RefreshData();
        pivot.CalculateData();

        // Iterate over all pivot fields (base fields) and output their display names
        Console.WriteLine("Pivot Fields Display Names:");
        foreach (PivotField field in pivot.BaseFields)
        {
            // If DisplayName is not set, fall back to the field's Name
            string displayName = string.IsNullOrEmpty(field.DisplayName) ? field.Name : field.DisplayName;
            Console.WriteLine($"- {displayName}");
        }

        // Save the workbook (optional, just to verify the pivot table was created)
        workbook.Save("PivotFieldsDemo.xlsx");
    }
}
