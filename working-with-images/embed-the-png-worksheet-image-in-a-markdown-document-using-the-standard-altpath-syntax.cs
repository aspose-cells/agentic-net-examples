// Title: Create a PNG snapshot of an Excel worksheet with Aspose.Cells in C# and embed it into a Markdown document
// Common Searches: how to export an Excel worksheet to a PNG file using Aspose.Cells C# | C# code to embed a generated PNG image into a Markdown file | Aspose.Cells SheetRender first page to PNG for documentation | write markdown with image link programmatically in .NET | set print area and render worksheet as PNG with Aspose.Cells
// Tags: Aspose.Cells SheetRender PNG export | C# generate worksheet image for documentation | ImageOrPrintOptions configure PNG resolution | embed generated image in Markdown using C# | set worksheet print area before rendering

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType enum

// The example creates a Workbook, fills a 10x5 range, optionally defines a print area, and uses ImageOrPrintOptions with SheetRender to save the first worksheet page as a PNG file. It then programmatically writes a Markdown file that embeds the PNG via the standard ![alt](path) syntax.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Fill the worksheet with some data (10 rows x 5 columns)
            for (int row = 0; row < 10; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Optional: define a print area to limit the rendered region
            sheet.PageSetup.PrintArea = "A1:E10";

            // -----------------------------------------------------------------
            // 2. Render the first (and only) page of the worksheet to a PNG file
            // -----------------------------------------------------------------
            ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,          // Ensure PNG output
                HorizontalResolution = 96,          // Default DPI (can be changed)
                VerticalResolution = 96,
                Transparent = false                 // Background will be white
            };

            SheetRender renderer = new SheetRender(sheet, renderOptions);

            // The worksheet may span multiple pages; we render the first page (index 0)
            string pngFileName = "worksheet.png";
            renderer.ToImage(0, pngFileName);

            Console.WriteLine($"Worksheet rendered to PNG: {Path.GetFullPath(pngFileName)}");

            // -----------------------------------------------------------------
            // 3. Create a Markdown file that embeds the generated PNG image
            // -----------------------------------------------------------------
            string markdownFileName = "output.md";
            string markdownContent = $"# Worksheet Image\n\n" +
                                     $"![Worksheet Image]({pngFileName})\n";

            File.WriteAllText(markdownFileName, markdownContent);
            Console.WriteLine($"Markdown file created: {Path.GetFullPath(markdownFileName)}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
