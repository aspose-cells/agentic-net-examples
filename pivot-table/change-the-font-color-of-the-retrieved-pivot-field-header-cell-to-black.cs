// Title: Change the font color of a pivot table row field header to black using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set pivot table row field header font color to black | How to style a pivot table header cell with Aspose.Cells .NET | Retrieve pivot field header cell by display name and apply black font in C# | Change font color of pivot table header in generated XLSX using Aspose.Cells | Apply custom style to pivot row label cell with Aspose.Cells API
// Tags: pivot table header font styling Aspose.Cells | apply black font color to pivot field header C# | retrieve pivot header cell by display name Aspose.Cells | set cell style for pivot row label Aspose.Cells | Aspose.Cells change pivot header color XLSX

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample data, builds a pivot table, refreshes it, retrieves the row field header cell using its display name, creates a style with a black font color, applies the style to the header cell, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data for the pivot table
        cells["A1"].Value = "Category";
        cells["B1"].Value = "Item";
        cells["C1"].Value = "Quantity";

        cells["A2"].Value = "Fruit";
        cells["B2"].Value = "Apple";
        cells["C2"].Value = 10;

        cells["A3"].Value = "Fruit";
        cells["B3"].Value = "Orange";
        cells["C3"].Value = 15;

        cells["A4"].Value = "Vegetable";
        cells["B4"].Value = "Carrot";
        cells["C4"].Value = 20;

        cells["A5"].Value = "Vegetable";
        cells["B5"].Value = "Broccoli";
        cells["C5"].Value = 12;

        // Add a pivot table based on the data range
        int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "DemoPivot");
        PivotTable pivot = sheet.PivotTables[pivotIndex];

        // Add fields: Category as row, Quantity as data
        pivot.AddFieldToArea(PivotFieldType.Row, "Category");
        pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

        // Refresh and calculate the pivot table so that headers are generated
        pivot.RefreshData();
        pivot.CalculateData();

        // Retrieve the header cell for the row field (Category)
        // The display name of the row field is its current DisplayName property
        string headerDisplayName = pivot.RowFields[0].DisplayName;
        Cell headerCell = pivot.GetCellByDisplayName(headerDisplayName);

        if (headerCell == null)
        {
            Console.WriteLine("Failed to locate the header cell for display name: " + headerDisplayName);
        }
        else
        {
            // Create a style with black font color
            Style blackFontStyle = workbook.CreateStyle();
            blackFontStyle.Font.Color = Color.Black;

            // Apply the style to the header cell
            headerCell.SetStyle(blackFontStyle);

            Console.WriteLine($"Header cell '{headerCell.Name}' font color set to black.");
        }

        // Save the workbook to verify the result
        string outputPath = "PivotFieldHeaderColorDemo.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine("Workbook saved to: " + outputPath);
    }
}
