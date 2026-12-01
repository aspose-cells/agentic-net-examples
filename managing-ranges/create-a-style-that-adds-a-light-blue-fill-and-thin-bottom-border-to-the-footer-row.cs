// Title: How to create a light‑blue fill style with a thin bottom border and apply it to a footer row using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set solid light blue background and thin bottom border for a specific row | apply custom style to footer row in Excel workbook with Aspose.Cells .NET | create and reuse a style with background color and bottom border in Aspose.Cells | C# Aspose.Cells use StyleFlag All to apply multiple formatting options at once | add light blue fill to Excel cells and thin border using Aspose.Cells API
// Tags: light blue background style Aspose.Cells | thin bottom border formatting C# | footer row cell styling Aspose.Cells | StyleFlag All property Aspose.Cells | solid fill color Aspose.Cells style

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, fills sample data, defines a style with a solid light‑blue background and a thin black bottom border, applies this style to every cell in the designated footer row using a StyleFlag, and saves the workbook as FooterStyleDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data (rows 0‑4)
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 3; col++)
                {
                    cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Footer row (row index 5)
            int footerRow = 5;
            for (int col = 0; col < 3; col++)
            {
                cells[footerRow, col].PutValue($"Footer {col + 1}");
            }

            // Create a style with light blue fill and thin bottom border
            Style footerStyle = workbook.CreateStyle();

            // Fill: solid light blue
            footerStyle.Pattern = BackgroundType.Solid;
            footerStyle.ForegroundColor = Color.LightBlue; // CellsColor can be set via System.Drawing.Color

            // Bottom border: thin black
            footerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            footerStyle.Borders[BorderType.BottomBorder].Color = Color.Black;

            // Apply all style attributes
            StyleFlag flag = new StyleFlag { All = true };

            // Apply the style to each cell in the footer row
            for (int col = 0; col < 3; col++)
            {
                cells[footerRow, col].SetStyle(footerStyle, flag);
            }

            // Save the workbook
            string outputPath = "FooterStyleDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
