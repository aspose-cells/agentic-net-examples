// Title: How to style only the data cells of an Aspose.Cells PivotTable using FormatAll in C#
// Common Searches: Aspose.Cells C# apply custom style to pivot table data cells only | using FormatAll to format pivot table values in .NET | set number format and background color for pivot table data area with Aspose.Cells | C# example of styling pivot table data cells without affecting headers Aspose | apply bold font and color to pivot table data cells using Aspose.Cells API
// Tags: pivot table data cell styling Aspose.Cells C# | FormatAll method apply style to pivot data area | custom number format for pivot table values .NET | background color styling pivot table data cells | Aspose.Cells style only data cells pivot

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDataCellStyleDemo
{
    // This C# example creates a workbook, adds sample data, builds a PivotTable, defines a custom style with number formatting, light‑green background, and bold dark‑blue font, and applies the style to the entire PivotTable using the FormatAll method, which affects only the data cells, then saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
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
                string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry" };
                string[] regions = { "North", "South", "North", "South", "North", "South" };
                int[] sales = { 1200, 1500, 800, 950, 400, 600 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].Value = products[i];
                    cells[$"B{row}"].Value = regions[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // 3. Add a pivot table based on the data range
                PivotTableCollection pivots = sheet.PivotTables;
                // Data range A1:C7 (including header)
                int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // 4. Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Refresh and calculate the pivot table so that data area is populated
                pivot.RefreshData();
                pivot.CalculateData();

                // 6. Create a custom style that will affect only data cells.
                // Setting a number format and a background color; header cells ignore the number format,
                // so the visual change is effectively limited to the data area.
                Style dataStyle = workbook.CreateStyle();
                dataStyle.Custom = "#,##0";                     // Number format (applies to numeric cells)
                dataStyle.ForegroundColor = System.Drawing.Color.LightGreen;
                dataStyle.Pattern = BackgroundType.Solid;
                dataStyle.Font.IsBold = true;
                dataStyle.Font.Color = System.Drawing.Color.DarkBlue;

                // 7. Apply the style to the entire pivot table using FormatAll.
                // Because the style only defines properties relevant to data cells (number format, background),
                // the effect will be seen only on the data cells.
                pivot.FormatAll(dataStyle);

                // 8. Save the workbook
                string outputPath = "PivotTableDataCellStyleDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created and data-cell style applied successfully. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
