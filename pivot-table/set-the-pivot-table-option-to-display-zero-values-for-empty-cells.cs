// Title: How to configure an Aspose.Cells PivotTable in C# to display zero for empty cells
// Common Searches: Aspose.Cells C# pivot table show zero for null values | set DisplayNullString true and NullString 0 in Aspose.Cells pivot | C# example to replace blank cells with 0 in Excel pivot using Aspose.Cells | Aspose.Cells pivot table zero for missing data .NET | display empty cells as 0 in Aspose.Cells generated XLSX pivot
// Tags: Aspose.Cells pivot DisplayNullString option | C# Aspose.Cells set NullString zero | Excel pivot null handling with Aspose.Cells | Aspose.Cells generate XLSX pivot zero values | Aspose.Cells pivot table empty cell display

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotZeroValuesDemo
{
    // The sample creates a workbook, adds product‑sales data containing null entries, builds a pivot table, assigns row, column, and data fields, enables DisplayNullString and sets NullString to "0" so empty cells appear as zero, refreshes and calculates the pivot, applies a built‑in style, and saves the file as an XLSX workbook.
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

                // Populate sample data with some empty (null) cells
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue("North");
                cells["C2"].PutValue(1200);

                cells["A3"].PutValue("Apple");
                cells["B3"].PutValue("South");
                cells["C3"].PutValue(null); // Empty cell – should appear as 0 in pivot

                cells["A4"].PutValue("Banana");
                cells["B4"].PutValue("North");
                cells["C4"].PutValue(800);

                cells["A5"].PutValue("Banana");
                cells["B5"].PutValue("South");
                cells["C5"].PutValue(null); // Empty cell – should appear as 0 in pivot

                // Define the source range for the pivot table
                string sourceRange = "A1:C5";

                // Add a pivot table to the worksheet
                // The pivot will be placed starting at cell E3
                int pivotIndex = sheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot fields
                // Row field: Product
                // Column field: Region
                // Data field: Sales (sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Set the option to display zero values for empty cells
                // By enabling DisplayNullString and setting NullString to "0"
                pivot.DisplayNullString = true;
                pivot.NullString = "0";

                // Refresh the pivot cache and calculate the data
                pivot.RefreshData();
                pivot.CalculateData();

                // Optional: Apply a built‑in style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Save the workbook to disk
                string outputPath = "PivotTableZeroValuesDemo.xlsx";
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
