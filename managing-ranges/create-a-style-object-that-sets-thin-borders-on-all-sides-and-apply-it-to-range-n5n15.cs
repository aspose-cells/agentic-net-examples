// Title: How to apply thin black borders to cells N5 through N15 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set thin border on range N5:N15 | Apply border style to specific column range in Excel with Aspose.Cells | Create and apply a style with thin black borders to a cell range using Aspose.Cells .NET | C# code to add thin borders to cells N5 to N15 in an XLSX workbook | Using StyleFlag to apply only borders in Aspose.Cells for .NET
// Tags: border style creation Aspose.Cells C# | range border formatting Aspose.Cells | StyleFlag for border-only application .NET | Excel column N border styling Aspose.Cells | black cell borders in XLSX using Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace ApplyThinBordersToRange
{
    // The example creates a new workbook, optionally fills cells N5‑N15 with sample data, defines a Style with thin black borders on all sides, uses a StyleFlag to restrict formatting to borders, applies the style to the N5:N15 range, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                string outputPath = "ThinBorders_N5_N15.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // OPTIONAL: Fill the range with sample data so the result is visible
                for (int row = 4; row <= 14; row++) // Rows are zero‑based (N5 is row 4)
                {
                    worksheet.Cells[row, 13].PutValue($"Row {row + 1}");
                }

                // Create a new style and set thin borders on all four sides
                Style thinBorderStyle = workbook.CreateStyle();
                thinBorderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                thinBorderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                thinBorderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                thinBorderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                // Set border color (black)
                thinBorderStyle.Borders[BorderType.TopBorder].Color = Color.Black;
                thinBorderStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
                thinBorderStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
                thinBorderStyle.Borders[BorderType.RightBorder].Color = Color.Black;

                // Create a StyleFlag that enables only border application
                StyleFlag flag = new StyleFlag { Borders = true };

                // Create the target range N5:N15 (column N = index 13, rows 5‑15 = indices 4‑14)
                AsposeRange targetRange = worksheet.Cells.CreateRange("N5:N15");

                // Apply the style to the range using the flag
                targetRange.ApplyStyle(thinBorderStyle, flag);

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'. Thin borders applied to range N5:N15.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
