// Title: Apply a custom bold font and yellow background style to range E2:E10 with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply bold font and yellow fill to a specific cell range | Create and apply a custom style to cells E2 through E10 in a .NET workbook | Using StyleFlag to format a range of cells with Aspose.Cells .NET | How to set a solid yellow background for a range in Aspose.Cells C# | Programmatically style a column range with bold text in Aspose.Cells
// Tags: custom cell style creation Aspose.Cells | apply style to specific range Aspose.Cells | bold font with solid yellow background Aspose.Cells | using StyleFlag for full style application C# | formatting Excel range programmatically Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, defines a custom style with a bold font and solid yellow background, builds the range E2:E10, and applies the style to the entire range using a StyleFlag that enables all style attributes. Sample data is written to the cells for visual verification, and the workbook is saved as StyledRange.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a custom style with bold font and yellow background
            Style customStyle = workbook.CreateStyle();
            customStyle.Font.IsBold = true;
            customStyle.Pattern = BackgroundType.Solid;
            customStyle.ForegroundColor = Color.Yellow;

            // Define the target range E2:E10 (use fully qualified Aspose.Cells.Range to avoid ambiguity)
            Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange("E2", "E10");

            // Apply the style to the entire range
            StyleFlag flag = new StyleFlag { All = true };
            targetRange.ApplyStyle(customStyle, flag);

            // Optional: put sample data to visualize the style
            for (int row = 1; row <= 9; row++) // rows are zero‑based; row 1 = E2
            {
                worksheet.Cells[row, 4].PutValue($"Row {row + 1}");
            }

            // Save the workbook
            string outputPath = "StyledRange.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
