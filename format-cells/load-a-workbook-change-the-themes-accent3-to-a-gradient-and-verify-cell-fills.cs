// Title: Create and verify a vertical two‑color gradient fill for a cell using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set vertical two‑color gradient fill for a specific cell | how to read back gradient fill settings from a cell style with Aspose.Cells .NET | apply custom theme accent gradient to a worksheet cell using Aspose.Cells in C# | verify cell fill colors after applying gradient style in Aspose.Cells | save workbook after modifying cell style with gradient using Aspose.Cells
// Tags: add vertical gradient fill to cell Aspose.Cells | cell style gradient verification Aspose.Cells .NET | retrieve two‑color gradient settings from cell Aspose.Cells | custom theme accent gradient fill Aspose.Cells | save workbook after gradient style Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an existing workbook, creates a style with a vertical two‑color gradient (red to blue), applies the style to cell A1, reads back the gradient settings to confirm the colors and gradient type, and saves the modified workbook as output.xlsx.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("Accent3 Gradient Test");

            // Create a style with a two‑color vertical gradient (Red → Blue)
            Style style = workbook.CreateStyle();
            style.SetTwoColorGradient(Color.Red, Color.Blue, GradientStyleType.Vertical, 1);
            style.IsGradient = true;               // Mark the fill as a gradient
            style.Pattern = BackgroundType.Solid;   // Solid pattern to make the gradient visible

            // Apply the style to the cell
            cell.SetStyle(style);

            // Verify the cell's fill settings
            Style appliedStyle = cell.GetStyle();
            TwoColorGradient gradient = appliedStyle.GetTwoColorGradientSetting();

            Console.WriteLine("Verification of cell A1 fill:");
            Console.WriteLine($"  Gradient Color 1 : {gradient.Color1}");
            Console.WriteLine($"  Gradient Color 2 : {gradient.Color2}");
            Console.WriteLine($"  Gradient Style   : {gradient.GradientStyleType}");
            Console.WriteLine($"  Gradient Variant : {gradient.Variant}");

            bool colorsMatch = gradient.Color1.ToArgb() == Color.Red.ToArgb() &&
                               gradient.Color2.ToArgb() == Color.Blue.ToArgb();

            Console.WriteLine($"  Colors match expected gradient? {(colorsMatch ? "Yes" : "No")}");

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
