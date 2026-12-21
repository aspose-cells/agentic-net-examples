// Title: How to apply a light blue fill to a pivot table header cell using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set background color of pivot table header cell | Retrieve pivot field header by display name and apply style in .NET | Change pivot data field header fill to light blue using Aspose.Cells | Apply solid fill pattern to pivot table header cell programmatically | Style pivot table header cell with custom color in C# Aspose.Cells
// Tags: pivot header cell style Aspose.Cells | solid background fill for pivot field | C# GetCellByDisplayName styling | light blue fill color in Excel pivot table | Aspose.Cells style object pattern solid

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotHeaderFillDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table on A1:C5, renames the data field to "Total Sales", refreshes and calculates the pivot, retrieves the header cell by its display name using GetCellByDisplayName, creates a style with a LightBlue solid fill and bold font, applies the style to the header cell, and saves the workbook as PivotHeaderLightBlue.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Populate sample data for the pivot table
            // Header row
            cells["A1"].Value = "Product";
            cells["B1"].Value = "Region";
            cells["C1"].Value = "Sales";

            // Data rows
            cells["A2"].Value = "Apple";
            cells["B2"].Value = "North";
            cells["C2"].Value = 1200;

            cells["A3"].Value = "Apple";
            cells["B3"].Value = "South";
            cells["C3"].Value = 850;

            cells["A4"].Value = "Orange";
            cells["B4"].Value = "North";
            cells["C4"].Value = 950;

            cells["A5"].Value = "Orange";
            cells["B5"].Value = "South";
            cells["C5"].Value = 1100;

            // 3. Add a pivot table based on the data range
            // The source range is A1:C5 (including headers)
            int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // 4. Add fields to the pivot table
            // Row field: Product
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            // Column field: Region
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            // Data field: Sales
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // 5. Set a custom display name for the data field (this will be the header we target)
            pivot.DataFields[0].DisplayName = "Total Sales";

            // 6. Refresh and calculate the pivot table so that the header cell exists
            pivot.RefreshData();
            pivot.CalculateData();

            // 7. Retrieve the header cell by its display name
            string headerDisplayName = "Total Sales";
            Cell headerCell = pivot.GetCellByDisplayName(headerDisplayName);

            if (headerCell == null)
            {
                Console.WriteLine($"Unable to locate the header cell for display name \"{headerDisplayName}\".");
            }
            else
            {
                // 8. Create a style with a light blue fill
                Style lightBlueStyle = workbook.CreateStyle();
                lightBlueStyle.ForegroundColor = Color.LightBlue;
                lightBlueStyle.Pattern = BackgroundType.Solid;
                // Optional: make the font bold for better visibility
                lightBlueStyle.Font.IsBold = true;

                // 9. Apply the style to the retrieved header cell
                headerCell.SetStyle(lightBlueStyle);

                Console.WriteLine($"Applied light blue fill to cell {headerCell.Name} (Row {headerCell.Row}, Column {headerCell.Column}).");
            }

            // 10. Save the workbook to verify the result
            string outputPath = "PivotHeaderLightBlue.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
    }
}
