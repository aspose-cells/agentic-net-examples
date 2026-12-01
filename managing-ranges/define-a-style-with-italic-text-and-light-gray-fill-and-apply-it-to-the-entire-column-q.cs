// Title: How to format column Q with italic font and light gray background using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# apply italic style to an entire column | Set light gray fill for column Q in an Excel workbook with Aspose.Cells | Use StyleFlag to format a whole column in Aspose.Cells .NET | Apply font and fill style to column Q programmatically with Aspose.Cells | C# Aspose.Cells apply solid background color to a column
// Tags: column formatting with StyleFlag Aspose.Cells | italic font style Aspose.Cells .NET | light gray fill Aspose.Cells column | apply style to column Q Excel Aspose.Cells | C# Aspose.Cells column style application

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, defines a style with italic text and a light‑gray solid fill, configures a StyleFlag to apply all style attributes, applies the style to the entire column Q (index 16) using ApplyStyle, and saves the file as StyledColumnQ.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook (or load an existing one if you have a file)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook(); // creates an empty workbook with one worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Demo";

            // Optional: put some sample data in column Q to see the effect
            for (int row = 0; row < 10; row++)
            {
                worksheet.Cells[row, 16].PutValue($"Row {row + 1}");
            }

            // -----------------------------------------------------------------
            // 2. Define a style: italic text + light gray fill
            // -----------------------------------------------------------------
            Style style = workbook.CreateStyle();

            // Font: italic
            style.Font.IsItalic = true;

            // Fill: solid light gray background
            style.Pattern = BackgroundType.Solid;
            style.ForegroundColor = Color.LightGray;   // light gray fill

            // -----------------------------------------------------------------
            // 3. Define a StyleFlag indicating which parts of the style to apply
            // -----------------------------------------------------------------
            StyleFlag flag = new StyleFlag
            {
                All = true   // apply all style attributes (font, fill, etc.)
            };

            // -----------------------------------------------------------------
            // 4. Apply the style to the entire column Q (index 16, zero‑based)
            // -----------------------------------------------------------------
            // The Columns collection gives access to a whole column.
            // ApplyStyle will affect every cell in that column, existing and future.
            worksheet.Cells.Columns[16].ApplyStyle(style, flag);

            // -----------------------------------------------------------------
            // 5. Save the workbook
            // -----------------------------------------------------------------
            string outputPath = "StyledColumnQ.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
