// Title: How to create and apply a custom red‑font style to a specific cell in an Aspose.Cells pivot table (C#)
// Common Searches: Aspose.Cells C# apply custom style to a pivot table cell using PivotTable.Format | set red bold font for a pivot table cell in Aspose.Cells .NET | create a Style object with background color for Aspose.Cells pivot tables | format the first cell of a pivot table programmatically with Aspose.Cells | use PivotTable.Format overload to style pivot table data area in C#
// Tags: Aspose.Cells custom pivot cell style | PivotTable.Format C# example | Aspose.Cells red font style | Aspose.Cells solid background style | Aspose.Cells Style object creation

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotStyleDemo
{
    // The example creates a workbook, adds sample sales data, builds a pivot table, defines a custom Style with a red bold Calibri font and a light‑yellow solid background, applies the style to the top‑left cell of the pivot table via PivotTable.Format(0,0,customStyle), and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputFile = "PivotTableStyleDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table
                // Header row
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Region");
                worksheet.Cells["C1"].PutValue("Sales");

                // Data rows
                worksheet.Cells["A2"].PutValue("Beverages");
                worksheet.Cells["B2"].PutValue("North");
                worksheet.Cells["C2"].PutValue(1200);

                worksheet.Cells["A3"].PutValue("Beverages");
                worksheet.Cells["B3"].PutValue("South");
                worksheet.Cells["C3"].PutValue(850);

                worksheet.Cells["A4"].PutValue("Snacks");
                worksheet.Cells["B4"].PutValue("North");
                worksheet.Cells["C4"].PutValue(560);

                worksheet.Cells["A5"].PutValue("Snacks");
                worksheet.Cells["B5"].PutValue("South");
                worksheet.Cells["C5"].PutValue(730);

                // 3. Add a pivot table that will be placed starting at cell D5
                // The source range is the whole data block (including headers)
                int pivotIndex = worksheet.PivotTables.Add("A1:C5", "D5", "SalesPivot");
                PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

                // 4. Configure the pivot table fields
                // Row area: Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                // Column area: Region
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
                // Data area: Sales (sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Populate the pivot table with calculated data
                pivotTable.CalculateData();

                // 6. Create a custom style
                Style customStyle = workbook.CreateStyle();

                // Set the font color to red and make it bold
                customStyle.Font.Color = Color.Red;
                customStyle.Font.IsBold = true;
                customStyle.Font.Size = 12;
                customStyle.Font.Name = "Calibri";

                // Optional: give the cell a light yellow background
                customStyle.ForegroundColor = Color.LightYellow;
                customStyle.Pattern = BackgroundType.Solid;

                // 7. Apply the style using PivotTable.Format
                // The Format(row, column, style) overload formats a cell inside the pivot area.
                // Row and column are zero‑based indexes relative to the pivot table's top‑left cell.
                // Here we format the very first cell (the top‑left corner of the pivot table).
                pivotTable.Format(0, 0, customStyle);

                // 8. Save the workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created and styled successfully. File saved as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred while creating the styled pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
