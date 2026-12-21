// Title: How to apply a dense hatch (ThickDiagonalCrosshatch) fill pattern to header cells in an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set thick diagonal crosshatch pattern for a range of cells | C# apply custom hatch fill to header row in Excel with Aspose.Cells | How to define foreground and background colors for a hatch style in Aspose.Cells | Saving an Excel workbook with patterned header cells using Aspose.Cells .NET | AutoFit columns after applying cell style with hatch pattern in Aspose.Cells
// Tags: hatch fill pattern for Excel cells using Aspose.Cells | custom header style with dense pattern C# | set cell foreground and background colors Aspose.Cells | apply style to cell range Aspose.Cells .NET | auto fit columns after styling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, defines the header range A1:D1, builds a style with a ThickDiagonalCrosshatch pattern, sets dark blue foreground and light yellow background colors, enables fill application, assigns the style to each header cell, auto‑fits the columns, and saves the file as HeaderPatternDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Define the header range (A1 to D1)
            int firstRow = 0; // zero‑based index for row 1
            int firstCol = 0; // column A
            int lastCol = 3;  // column D

            // Create a style for the header cells
            Style headerStyle = workbook.CreateStyle();

            // Set a dense hatch pattern – using ThickDiagonalCrosshatch as a dense hatch
            headerStyle.Pattern = BackgroundType.ThickDiagonalCrosshatch;

            // Define foreground (the hatch lines) and background colors
            headerStyle.ForegroundColor = Color.DarkBlue;   // color of the hatch lines
            headerStyle.BackgroundColor = Color.LightYellow; // background fill color

            // Ensure the fill properties are applied
            headerStyle.IsFillApplied = true;

            // Apply the style to each header cell in the range
            for (int col = firstCol; col <= lastCol; col++)
            {
                Cell cell = sheet.Cells[firstRow, col];
                cell.PutValue($"Header {col + 1}");
                cell.SetStyle(headerStyle); // apply the style directly
            }

            // Adjust column widths for better visibility
            sheet.AutoFitColumns(firstCol, lastCol);

            // Save the workbook
            string outputPath = "HeaderPatternDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
