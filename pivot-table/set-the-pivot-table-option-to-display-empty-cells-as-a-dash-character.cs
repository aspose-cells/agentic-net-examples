// Title: Display a dash (“-”) for empty cells in an Aspose.Cells pivot table using C#
// Common Searches: Aspose.Cells C# set empty pivot table cells to dash | show null values as '-' in Excel pivot with Aspose.Cells .NET | how to use DisplayNullString property in Aspose.Cells pivot table C# | replace blank cells with hyphen in Aspose.Cells pivot table example | C# Aspose.Cells pivot table display dash for missing data
// Tags: Aspose.Cells pivot DisplayNullString | C# set pivot null string dash | Excel pivot empty cell placeholder | Aspose.Cells pivot table formatting | C# Aspose.Cells save workbook with pivot

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample data containing null values, builds a pivot table, configures row, column, and data fields, enables the DisplayNullString option, sets the NullString to "-", refreshes and calculates the pivot data, and saves the file as PivotDisplayDash.xlsx.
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

            // Populate sample data with some null (empty) values
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue("North");
            cells["C2"].PutValue(1200);

            cells["A3"].PutValue("Apple");
            cells["B3"].PutValue("South");
            cells["C3"].PutValue(null); // empty sales

            cells["A4"].PutValue("Banana");
            cells["B4"].PutValue("North");
            cells["C4"].PutValue(800);

            cells["A5"].PutValue(null); // empty product
            cells["B5"].PutValue("South");
            cells["C5"].PutValue(500);

            // Define the source range for the pivot table
            string sourceRange = "A1:C5";

            // Add a pivot table to the worksheet
            int pivotIndex = sheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure the pivot fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Set the option to display empty cells as a dash ("-")
            pivot.DisplayNullString = true;
            pivot.NullString = "-";

            // Refresh the pivot cache and calculate the data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotDisplayDash.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
