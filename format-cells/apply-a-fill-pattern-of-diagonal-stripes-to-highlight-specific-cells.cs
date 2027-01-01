using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some cells so the effect can be seen
            worksheet.Cells["B2"].PutValue("Highlight 1");
            worksheet.Cells["C3"].PutValue("Highlight 2");
            worksheet.Cells["D4"].PutValue("Highlight 3");

            // Create a style that uses the diagonal stripe pattern
            Style diagonalStripeStyle = workbook.CreateStyle();
            diagonalStripeStyle.Pattern = BackgroundType.DiagonalStripe; // pattern type
            diagonalStripeStyle.ForegroundColor = Color.Yellow;           // color of the stripe
            diagonalStripeStyle.BackgroundColor = Color.LightBlue;        // base fill color

            // Configure a StyleFlag to apply only the fill (cell shading)
            StyleFlag flag = new StyleFlag
            {
                CellShading = true // ensures the pattern and colors are applied
            };

            // Apply the style to a specific range (B2:D4)
            // Resolve ambiguity between Aspose.Cells.Range and System.Range
            Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange("B2:D4");
            targetRange.ApplyStyle(diagonalStripeStyle, flag);

            // Save the workbook
            string outputPath = "DiagonalStripeDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}