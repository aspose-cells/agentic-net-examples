// Title: Create a font style with family, size, and color and apply it to cells and ranges using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set cell font family and size programmatically | Apply a custom font style to a range of cells in Aspose.Cells .NET | Use StyleFlag to copy all style attributes when applying a style in Aspose.Cells | Set font color and size for multiple cells with Aspose.Cells workbook | Create and reuse a Style object for cells in Aspose.Cells C#
// Tags: create font style Aspose.Cells C# | apply style to range Aspose.Cells | StyleFlag apply all style attributes Aspose.Cells | set font name size color workbook | SetStyle vs ApplyStyle Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a Workbook, defines a Style with Calibri 14‑point dark blue font, applies the style to a single cell (B2) using SetStyle and to a range (A1:C3) using ApplyStyle with a StyleFlag that enables all attributes, then saves the workbook as StyledWorkbook.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Create a style that sets the font family and size
            // ------------------------------------------------------------
            Style fontStyle = workbook.CreateStyle();
            fontStyle.Font.Name = "Calibri";               // Font family
            fontStyle.Font.Size = 14;                      // Font size (points)
            fontStyle.Font.Color = Color.DarkBlue;         // Optional: set a color

            // ------------------------------------------------------------
            // 2. Apply the style to desired cells
            // ------------------------------------------------------------
            // Example 1: Apply to a single cell (B2)
            worksheet.Cells["B2"].SetStyle(fontStyle);

            // Example 2: Apply to a range of cells (A1:C3)
            // Fully qualify Aspose.Cells.Range to avoid ambiguity with System.Range
            Aspose.Cells.Range range = worksheet.Cells.CreateRange("A1:C3");
            // Apply the style to the range with all style attributes enabled
            StyleFlag flag = new StyleFlag { All = true };
            range.ApplyStyle(fontStyle, flag);

            // ------------------------------------------------------------
            // 3. Save the workbook
            // ------------------------------------------------------------
            string outputFile = "StyledWorkbook.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
