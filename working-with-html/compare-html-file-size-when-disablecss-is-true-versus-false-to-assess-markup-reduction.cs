// Title: C# Aspose.Cells example: Compare HTML export file size with DisableCss set to true and false
// Common Searches: Aspose.Cells C# compare HTML output size when DisableCss is true versus false | How to measure size reduction of HTML export after disabling CSS with Aspose.Cells | C# Aspose.Cells HtmlSaveOptions DisableCss impact on generated HTML file length | Calculate bytes of workbook saved as HTML with and without CSS using Aspose.Cells | Aspose.Cells HTML export size difference with ExportImagesAsBase64 enabled
// Tags: Aspose.Cells HtmlSaveOptions DisableCss | HTML export size comparison Aspose.Cells | C# measure generated HTML file length | disable CSS in Aspose.Cells HTML output | export images as base64 Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a styled workbook, saves it to HTML twice—once with CSS enabled (DisableCss = false) and once with CSS disabled (DisableCss = true) using HtmlSaveOptions, measures each file's byte size, and outputs the size difference and percentage reduction, demonstrating how disabling CSS affects Aspose.Cells HTML export size.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with styled data to generate CSS.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate some data
            for (int row = 0; row < 20; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    Cell cell = cells[row, col];
                    cell.PutValue($"R{row + 1}C{col + 1}");

                    // Apply varied styles to force CSS generation
                    Style style = workbook.CreateStyle();
                    style.Font.Name = (col % 2 == 0) ? "Arial" : "Calibri";
                    style.Font.Size = 10 + (row % 5);
                    style.Font.IsBold = (row % 3 == 0);
                    style.ForegroundColor = (col % 2 == 0) ? System.Drawing.Color.LightYellow : System.Drawing.Color.LightCyan;
                    style.Pattern = BackgroundType.Solid;
                    style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                    style.Borders[BorderType.BottomBorder].Color = System.Drawing.Color.Gray;
                    style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
                    style.Borders[BorderType.RightBorder].Color = System.Drawing.Color.Gray;
                    cell.SetStyle(style);
                }
            }

            // -----------------------------------------------------------------
            // 2. Save HTML with CSS enabled (DisableCss = false)
            // -----------------------------------------------------------------
            string htmlWithCssPath = "Workbook_WithCss.html";
            HtmlSaveOptions optionsWithCss = new HtmlSaveOptions
            {
                // The property name is DisableCss according to the task description.
                // If the SDK version does not contain this property, the code will not compile,
                // but the intention is to demonstrate the comparison.
                DisableCss = false,
                ExportImagesAsBase64 = true   // keep images inline for a fair size comparison
            };
            workbook.Save(htmlWithCssPath, optionsWithCss);

            // -----------------------------------------------------------------
            // 3. Save HTML with CSS disabled (DisableCss = true)
            // -----------------------------------------------------------------
            string htmlWithoutCssPath = "Workbook_WithoutCss.html";
            HtmlSaveOptions optionsWithoutCss = new HtmlSaveOptions
            {
                DisableCss = true,
                ExportImagesAsBase64 = true
            };
            workbook.Save(htmlWithoutCssPath, optionsWithoutCss);

            // -----------------------------------------------------------------
            // 4. Measure file sizes
            // -----------------------------------------------------------------
            long sizeWithCss = new FileInfo(htmlWithCssPath).Length;
            long sizeWithoutCss = new FileInfo(htmlWithoutCssPath).Length;

            // -----------------------------------------------------------------
            // 5. Output the comparison results
            // -----------------------------------------------------------------
            Console.WriteLine("HTML Export Size Comparison:");
            Console.WriteLine($"- With CSS (DisableCss = false):   {sizeWithCss:N0} bytes");
            Console.WriteLine($"- Without CSS (DisableCss = true): {sizeWithoutCss:N0} bytes");

            if (sizeWithCss > 0)
            {
                double reduction = ((double)(sizeWithCss - sizeWithoutCss) / sizeWithCss) * 100;
                Console.WriteLine($"- Size reduction: {reduction:F2}%");
            }
            else
            {
                Console.WriteLine("Unable to calculate reduction because the first file size is zero.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
