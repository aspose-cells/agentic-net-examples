// Title: How to color the entire rows of cells C5:C9 light gray using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set light gray background for rows 5 to 9 | Apply style to entire rows of a specific range in Excel with Aspose.Cells .NET | Create a range C5:C9 and color the whole rows using Aspose.Cells API | C# Aspose.Cells example to format rows based on a cell range | How to use EntireRow property in Aspose.Cells to style rows
// Tags: apply style to entire rows Aspose.Cells | create range C5:C9 Aspose.Cells | set light gray row background .NET | use EntireRow property Aspose.Cells | Excel workbook row formatting C#

using System;
using System.Drawing;
using Aspose.Cells;

// The sample creates a workbook, defines the range C5:C9, expands it to the full rows with the EntireRow property, builds a solid light‑gray style, applies the style to those rows using a StyleFlag, and saves the file as RowsC5_C9_LightGray.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Define the range for cells C5:C9 (row index 4, column index 2, 5 rows, 1 column)
            Aspose.Cells.Range cRange = sheet.Cells.CreateRange(4, 2, 5, 1);

            // Expand the range to cover the entire rows of the selected cells
            Aspose.Cells.Range entireRows = cRange.EntireRow;

            // Create a style with light gray background
            Style style = workbook.CreateStyle();
            style.Pattern = BackgroundType.Solid;
            style.ForegroundColor = Color.LightGray;

            // Apply the style to the entire rows
            StyleFlag flag = new StyleFlag { All = true };
            entireRows.ApplyStyle(style, flag);

            // Save the workbook to verify the result
            string outputPath = "RowsC5_C9_LightGray.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
