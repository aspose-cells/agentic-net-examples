// Title: How to create a custom Style and apply it to a specific PivotTable cell using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set font color and background for a single pivot table cell | Apply custom style to pivot table header cell with PivotTable.Format in .NET | Create and use a Style object to format pivot table cells in Aspose.Cells | Change font to red and bold in a pivot table cell using Aspose.Cells API | Save workbook after styling a pivot table cell with Aspose.Cells C# example
// Tags: Aspose.Cells custom pivot table cell style C# | PivotTable.Format method styling example | Style object font color background Aspose.Cells | specific pivot table cell formatting Aspose.Cells | create style set bold red font Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotStyleDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, defines a custom Style with a red bold font and light‑yellow background, applies this style to the top‑left header cell of the pivot table using PivotTable.Format, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                // Header row
                worksheet.Cells["A1"].Value = "Category";
                worksheet.Cells["B1"].Value = "Region";
                worksheet.Cells["C1"].Value = "Sales";

                // Data rows
                worksheet.Cells["A2"].Value = "Bikes";
                worksheet.Cells["B2"].Value = "North";
                worksheet.Cells["C2"].Value = 15000;

                worksheet.Cells["A3"].Value = "Bikes";
                worksheet.Cells["B3"].Value = "South";
                worksheet.Cells["C3"].Value = 12000;

                worksheet.Cells["A4"].Value = "Cars";
                worksheet.Cells["B4"].Value = "North";
                worksheet.Cells["C4"].Value = 30000;

                worksheet.Cells["A5"].Value = "Cars";
                worksheet.Cells["B5"].Value = "South";
                worksheet.Cells["C5"].Value = 25000;

                // Add a pivot table based on the data range A1:C5
                // Destination top‑left cell for the pivot table is D3
                int pivotIndex = worksheet.PivotTables.Add("A1:C5", "D3", "SalesPivot");
                PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

                // Configure the pivot table fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Populate the pivot table with calculated data
                pivotTable.CalculateData();

                // Create a custom style
                Style customStyle = workbook.CreateStyle();

                // Set the font color to red and make it bold
                customStyle.Font.Color = Color.Red;
                customStyle.Font.IsBold = true;
                customStyle.Font.Size = 12;
                customStyle.Font.Name = "Calibri";

                // Optionally set a background color to see the effect more clearly
                customStyle.ForegroundColor = Color.LightYellow;
                customStyle.Pattern = BackgroundType.Solid;

                // Apply the style to a specific cell inside the pivot table.
                // The cell coordinates are relative to the pivot table area (zero‑based).
                // Here we format the top‑left header cell (row 0, column 0) of the pivot table.
                pivotTable.Format(0, 0, customStyle);

                // Save the workbook to disk
                string outputPath = "PivotTableCustomStyleDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created and styled successfully. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors without hiding them
                Console.WriteLine("An error occurred while creating the pivot table or applying the style:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
