// Title: Renaming a hidden PivotField (e.g., Region to Territory) in an Aspose.Cells pivot table with C#
// Common Searches: C# Aspose.Cells hide a row field and then change its display name in a pivot table | How to set PivotField.DisplayName after hiding the field using Aspose.Cells | Aspose.Cells pivot table rename hidden field programmatically in .NET | Update business terminology for a hidden PivotField with Aspose.Cells C# example | Refresh pivot table after changing hidden field name using Aspose.Cells
// Tags: Aspose.Cells pivot field rename hidden | C# set PivotField DisplayName | Aspose.Cells hide row field ShowAllItems | refresh pivot table after field rename | save workbook as xlsx with Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotFieldRenameDemo
{
    // The C# sample creates a workbook, fills it with region, product, and sales data, adds a pivot table, hides the 'Region' row field by setting ShowAllItems to false, renames it to 'Territory' via DisplayName, refreshes and calculates the pivot, and saves the result as PivotFieldRenameDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -------------------------------------------------
            // 1. Populate sample data for the pivot table
            // -------------------------------------------------
            // Header row
            cells["A1"].Value = "Region";
            cells["B1"].Value = "Product";
            cells["C1"].Value = "Sales";

            // Data rows
            string[] regions = { "North", "South", "East", "West" };
            string[] products = { "Apple", "Banana", "Cherry" };
            Random rnd = new Random();

            int row = 1;
            for (int i = 0; i < 20; i++)
            {
                cells[row, 0].Value = regions[rnd.Next(regions.Length)];
                cells[row, 1].Value = products[rnd.Next(products.Length)];
                cells[row, 2].Value = rnd.Next(100, 1000);
                row++;
            }

            // -------------------------------------------------
            // 2. Create a pivot table based on the data range
            // -------------------------------------------------
            // Define the source range (A1:C21)
            string sourceRange = $"=Sheet1!A1:C{row}";
            // Destination top‑left cell for the pivot table
            string destination = "E3";

            // Add the pivot table to the worksheet
            int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            // Row field: Region
            // Column field: Product
            // Data field: Sales (sum)
            pivot.AddFieldToArea(PivotFieldType.Row, "Region");
            pivot.AddFieldToArea(PivotFieldType.Column, "Product");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // -------------------------------------------------
            // 3. Hide the row field ("Region") and then rename it
            // -------------------------------------------------
            // Access the first row field (Region)
            PivotField regionField = pivot.RowFields[0];

            // Allow the field to be hidden via UI (optional, but required for some versions)
            regionField.DragToHide = true;

            // Hide the field programmatically
            // The PivotField does not expose a direct IsHidden property.
            // The typical way to hide a field is to set its ShowAllItems to false
            // and then refresh the pivot table.
            regionField.ShowAllItems = false;

            // Rename the hidden field to reflect new business terminology
            // For example, change "Region" to "Territory"
            regionField.DisplayName = "Territory";

            // -------------------------------------------------
            // 4. Refresh and calculate the pivot table
            // -------------------------------------------------
            pivot.RefreshData();
            pivot.CalculateData();

            // -------------------------------------------------
            // 5. Save the workbook and output verification info
            // -------------------------------------------------
            string outputPath = "PivotFieldRenameDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine("Pivot table created and saved to: " + outputPath);
            Console.WriteLine($"Original field name: Region");
            Console.WriteLine($"New display name after hiding: {regionField.DisplayName}");
            Console.WriteLine("Operation completed successfully.");
        }
    }
}
