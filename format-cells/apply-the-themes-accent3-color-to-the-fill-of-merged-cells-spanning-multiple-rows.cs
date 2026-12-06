// Title: How to fill a multi‑row merged range with the workbook's Accent3 theme color using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply Accent3 theme color to merged cells spanning multiple rows | Use GetThemeColor to set solid fill for a merged range in Aspose.Cells .NET | Apply only background fill to a merged cell block with StyleFlag in C# | Merge cells B2:C4 and style the background using workbook theme accent in Aspose.Cells | Retrieve workbook theme Accent3 and use it for merged cell shading in Excel via Aspose.Cells
// Tags: apply theme accent fill merged cells Aspose.Cells | GetThemeColor Accent3 C# | StyleFlag cell shading merged range | solid background style Aspose.Cells | merged range background theme color .NET

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsThemeAccentDemo
{
    // The example creates a workbook, merges cells B2:C4, obtains the workbook's Accent3 theme color with GetThemeColor, builds a solid fill style, applies only the fill to the merged range using a StyleFlag, adds sample text, and saves the file as MergedAccent3Demo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Define the start row/column and the size of the merged area
                // Example: merge cells B2:C4 (rows 1-3, columns 1-2 in zero‑based indexing)
                int startRow = 1;      // Row 2 in Excel (zero‑based)
                int startColumn = 1;   // Column B
                int totalRows = 3;     // Span 3 rows (B2:C4)
                int totalColumns = 2;  // Span 2 columns

                // Merge the cells
                sheet.Cells.Merge(startRow, startColumn, totalRows, totalColumns);

                // Obtain the merged range object (needed to apply style)
                Aspose.Cells.Range mergedRange = sheet.Cells.CreateRange(startRow, startColumn, totalRows, totalColumns);

                // Retrieve the theme's Accent3 color using GetThemeColor
                Color accent3 = workbook.GetThemeColor(ThemeColorType.Accent3);

                // Create a style with solid fill using the Accent3 color
                Style accentStyle = workbook.CreateStyle();
                accentStyle.Pattern = BackgroundType.Solid;
                accentStyle.ForegroundColor = accent3;

                // Define which style attributes to apply (only the fill)
                StyleFlag flag = new StyleFlag
                {
                    CellShading = true   // Apply background/fill
                };

                // Apply the style to the merged range
                mergedRange.ApplyStyle(accentStyle, flag);

                // Optional: put some text into the merged cell to visualize the result
                mergedRange[0, 0].PutValue("Merged cells with Accent3 fill");

                // Save the workbook
                string outputPath = "MergedAccent3Demo.xlsx";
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
}
