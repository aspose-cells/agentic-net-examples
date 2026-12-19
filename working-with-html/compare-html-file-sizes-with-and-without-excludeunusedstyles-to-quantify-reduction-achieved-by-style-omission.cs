// Title: Measure HTML export size reduction with Aspose.Cells C# by using the ExcludeUnusedStyles option
// Common Searches: C# Aspose.Cells how to compare HTML file size with and without ExcludeUnusedStyles | calculate percentage reduction of HTML output when ExcludeUnusedStyles is enabled in Aspose.Cells | Aspose.Cells HTML export size difference after excluding unused styles in .NET | determine impact of ExcludeUnusedStyles on generated HTML size using Aspose.Cells | measure HTML size savings by disabling unused styles in Aspose.Cells C#
// Tags: Aspose.Cells ExcludeUnusedStyles HTML export | HTML size reduction Aspose.Cells C# | compare HTML file sizes Aspose.Cells | style omission impact Aspose.Cells | C# workbook HTML export optimization

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

// The sample creates a workbook with 200 uniquely styled rows, saves it to HTML twice—once with ExcludeUnusedStyles disabled and once enabled—then reads both files, computes the byte and percentage reduction, and outputs the size comparison results.
class Program
{
    static void Main()
    {
        try
        {
            // Path for the generated HTML files
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlExport");
            Directory.CreateDirectory(outputDir);

            string htmlWithoutExclude = Path.Combine(outputDir, "Workbook_NoExclude.html");
            string htmlWithExclude = Path.Combine(outputDir, "Workbook_Exclude.html");

            // ------------------------------------------------------------
            // 1. Create a workbook with a large number of distinct styles
            // ------------------------------------------------------------
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Create 200 rows, each with a unique style (different font size & color)
            for (int row = 0; row < 200; row++)
            {
                // Put some text
                cells[row, 0].PutValue($"Row {row + 1}");

                // Create a new style for this cell
                Style style = wb.CreateStyle();
                style.Font.Name = "Arial";
                style.Font.Size = 10 + (row % 20);               // Vary size
                style.Font.Color = System.Drawing.Color.FromArgb(
                    50 + (row * 3) % 206,                         // Vary red
                    80 + (row * 5) % 176,                         // Vary green
                    120 + (row * 7) % 136);                       // Vary blue
                style.Font.IsBold = (row % 2 == 0);
                cells[row, 0].SetStyle(style);
            }

            // ------------------------------------------------------------
            // 2. Save HTML without excluding unused styles
            // ------------------------------------------------------------
            HtmlSaveOptions optionsWithoutExclude = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExcludeUnusedStyles = false,
                // Ensure deterministic output for size comparison
                ExportImagesAsBase64 = true,
                ExportWorksheetCSSSeparately = false
            };
            wb.Save(htmlWithoutExclude, optionsWithoutExclude);
            Console.WriteLine($"Saved HTML without excluding unused styles: {htmlWithoutExclude}");

            // ------------------------------------------------------------
            // 3. Save HTML with excluding unused styles
            // ------------------------------------------------------------
            HtmlSaveOptions optionsWithExclude = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExcludeUnusedStyles = true,
                ExportImagesAsBase64 = true,
                ExportWorksheetCSSSeparately = false
            };
            wb.Save(htmlWithExclude, optionsWithExclude);
            Console.WriteLine($"Saved HTML with excluding unused styles: {htmlWithExclude}");

            // ------------------------------------------------------------
            // 4. Compare file sizes
            // ------------------------------------------------------------
            long sizeWithout = new FileInfo(htmlWithoutExclude).Length;
            long sizeWith = new FileInfo(htmlWithExclude).Length;

            Console.WriteLine();
            Console.WriteLine("=== HTML Size Comparison ===");
            Console.WriteLine($"Size without ExcludeUnusedStyles : {sizeWithout:N0} bytes");
            Console.WriteLine($"Size with    ExcludeUnusedStyles : {sizeWith:N0} bytes");

            if (sizeWithout == 0)
            {
                Console.WriteLine("Warning: The first HTML file size is zero; cannot compute reduction.");
            }
            else
            {
                long reductionBytes = sizeWithout - sizeWith;
                double reductionPercent = (double)reductionBytes / sizeWithout * 100.0;
                Console.WriteLine($"Reduction in bytes               : {reductionBytes:N0} bytes");
                Console.WriteLine($"Reduction percentage             : {reductionPercent:F2}%");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
