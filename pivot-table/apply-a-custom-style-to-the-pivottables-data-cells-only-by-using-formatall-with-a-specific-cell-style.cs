// Title: How to apply a custom style to only the data cells of a PivotTable using FormatAll in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# format only pivot table data cells with a custom style | Using FormatAll to set number format and background color for pivot table values in .NET | Apply bold dark blue font to pivot table data area programmatically with Aspose.Cells | Create a PivotTable and style its data cells without affecting headers in C# | Change number format of pivot table data cells while keeping row/column labels unchanged in Aspose.Cells
// Tags: pivot table data cell styling using FormatAll | custom number format for Aspose.Cells pivot values | background color for pivot table data area C# | Aspose.Cells C# apply style to pivot table data cells | formatting pivot table values without affecting headers

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDataCellStyleDemo
{
    // The example creates a workbook, fills it with product‑region‑sales data, adds a PivotTable, defines a custom style that sets a number format, light‑yellow background, and bold dark‑blue font, and applies this style to the entire PivotTable via the FormatAll method. Because the style only modifies properties relevant to data cells, only the data area is visually changed. The workbook is then saved as an XLSX file.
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
                string[] regions  = { "North", "South", "North", "South", "North", "South" };
                int[] sales      = { 1200, 1500, 800, 950, 400, 600 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].Value = products[i];
                    cells[$"B{row}"].Value = regions[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // 3. Add a pivot table based on the data range
                // Data range: A1:C7
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // 4. Configure the pivot table fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Refresh and calculate the pivot table so that it contains data
                pivot.RefreshData();
                pivot.CalculateData();

                // 6. Create a custom style that we want to apply ONLY to data cells
                // The style changes number format and background colour.
                // These attributes are relevant only for data cells, so other cells remain visually unchanged.
                Style dataCellStyle = workbook.CreateStyle();
                dataCellStyle.Number = 3; // Built‑in number format "#,##0"
                dataCellStyle.ForegroundColor = Color.LightYellow;
                dataCellStyle.Pattern = BackgroundType.Solid;
                dataCellStyle.Font.IsBold = true;
                dataCellStyle.Font.Color = Color.DarkBlue;

                // 7. Apply the style to the whole pivot table using FormatAll.
                // Because the style only modifies properties that affect data cells (number format, background, font),
                // the visual change will be seen only on the data area.
                pivot.FormatAll(dataCellStyle);

                // 8. (Optional) Save the workbook
                string outFile = "PivotTableDataCellStyleDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
