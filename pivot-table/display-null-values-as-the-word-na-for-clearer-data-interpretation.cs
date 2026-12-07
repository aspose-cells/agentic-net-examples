// Title: How to show "N/A" for null cells in an Aspose.Cells pivot table using C#
// Common Searches: Aspose.Cells C# set custom null string for pivot table values | display N/A instead of blank cells in Aspose.Cells pivot table | C# pivot table null value handling with Aspose.Cells DisplayNullString | replace null sales data with N/A in Aspose.Cells pivot table | Aspose.Cells pivot table show placeholder for empty cells in .NET
// Tags: Aspose.Cells DisplayNullString property | pivot table null string C# | Aspose.Cells set NullString for Excel pivot | custom null placeholder in Excel pivot using Aspose | C# Aspose.Cells pivot table formatting

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample product and sales data containing null entries, builds a pivot table on the range, enables custom null string display by setting DisplayNullString to true and NullString to "N/A", refreshes and calculates the pivot data, and saves the file as PivotNullDisplayDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data with intentional null values
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Sales");

            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1500);

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(null); // Null sales

            cells["A4"].PutValue(null); // Null product name
            cells["B4"].PutValue(800);

            cells["A5"].PutValue("Cherry");
            cells["B5"].PutValue(null); // Null sales

            // Create a pivot table based on the data range A1:B5
            // Destination top‑left cell is D3 and the pivot table name is "PivotDemo"
            int pivotIndex = worksheet.PivotTables.Add("A1:B5", "D3", "PivotDemo");
            PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Configure the pivot table to display a custom string for null values
            pivotTable.DisplayNullString = true;   // Enable custom null string display
            pivotTable.NullString = "N/A";        // The string to show for nulls

            // Refresh the pivot cache and calculate the pivot data
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Save the workbook
            string outputPath = "PivotNullDisplayDemo.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the pivot table:");
            Console.WriteLine(ex.Message);
        }
    }
}
