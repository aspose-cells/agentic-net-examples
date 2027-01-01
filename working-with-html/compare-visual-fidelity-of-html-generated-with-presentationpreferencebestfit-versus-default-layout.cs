// Title: How to compare Aspose.Cells HTML output using PresentationPreference.BestFit versus the default layout in C#
// Common Searches: C# Aspose.Cells generate HTML with PresentationPreference true and compare to default export | Aspose.Cells HTML BestFit mode column width differences in .NET | Export workbook to HTML with gridlines and BestFit layout using Aspose.Cells | Visual comparison of merged cells and comments in Aspose.Cells HTML BestFit vs default | Measure file size of Aspose.Cells HTML output with and without PresentationPreference
// Tags: Aspose.Cells HTML export PresentationPreference | BestFit HTML rendering Aspose.Cells .NET | default vs BestFit HTML layout comparison | gridlines export Aspose.Cells HTML | merged cells comment rendering Aspose.Cells HTML

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace HtmlPresentationComparison
{
    // The sample creates a workbook with styled headers, a merged title row, and an HTML‑formatted comment, then saves two HTML files: one with the default layout and another with PresentationPreference set to true (BestFit mode). Both files include gridlines, and the program prints their file sizes, allowing developers to visually and quantitatively compare column widths, merged‑cell spacing, comment rendering, and overall page layout between the two export options.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the generated HTML files
            string defaultHtmlPath = Path.Combine(Environment.CurrentDirectory, "Workbook_Default.html");
            string bestFitHtmlPath = Path.Combine(Environment.CurrentDirectory, "Workbook_BestFit.html");

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with rich formatting to highlight
                //    differences between the two HTML rendering modes.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with various data types and formatting
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["C1"].PutValue("Launch Date");
                sheet.Cells["A2"].PutValue("SuperWidget");
                sheet.Cells["B2"].PutValue(199.99);
                sheet.Cells["C2"].PutValue(new DateTime(2023, 5, 15));

                // Apply header style
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Color = Color.White;
                headerStyle.ForegroundColor = Color.DarkBlue;
                headerStyle.Pattern = BackgroundType.Solid;
                sheet.Cells["A1:C1"].SetStyle(headerStyle);

                // Merge cells to create a title row
                sheet.Cells.Merge(4, 0, 1, 5); // Merge row 5, columns A-E
                sheet.Cells["A5"].PutValue("Quarterly Sales Overview");
                Style titleStyle = workbook.CreateStyle();
                titleStyle.Font.Size = 16;
                titleStyle.Font.IsBold = true;
                titleStyle.HorizontalAlignment = TextAlignmentType.Center;
                sheet.Cells["A5"].SetStyle(titleStyle);

                // Add a comment with HTML content (to test HtmlNote handling)
                Comment comment = sheet.Comments[sheet.Comments.Add("B2")];
                comment.HtmlNote = "<b>Special Offer:</b> 10% discount if ordered before end of month.";

                // Auto-fit rows and columns for better layout in the workbook
                sheet.AutoFitColumns();
                sheet.AutoFitRows();

                // -----------------------------------------------------------------
                // 2. Save HTML with default layout (PresentationPreference = false)
                // -----------------------------------------------------------------
                HtmlSaveOptions defaultOptions = new HtmlSaveOptions();
                defaultOptions.ExportGridLines = true; // make gridlines visible for comparison
                workbook.Save(defaultHtmlPath, defaultOptions);
                Console.WriteLine($"Default HTML saved to: {defaultHtmlPath}");

                // -----------------------------------------------------------------
                // 3. Save HTML with PresentationPreference = true (BestFit mode)
                // -----------------------------------------------------------------
                HtmlSaveOptions bestFitOptions = new HtmlSaveOptions();
                bestFitOptions.PresentationPreference = true; // Enable BestFit rendering
                bestFitOptions.ExportGridLines = true;
                workbook.Save(bestFitHtmlPath, bestFitOptions);
                Console.WriteLine($"BestFit HTML saved to: {bestFitHtmlPath}");

                // -----------------------------------------------------------------
                // 4. Report file sizes – a quick quantitative hint of differences.
                // -----------------------------------------------------------------
                FileInfo defaultInfo = new FileInfo(defaultHtmlPath);
                FileInfo bestFitInfo = new FileInfo(bestFitHtmlPath);
                Console.WriteLine();
                Console.WriteLine("=== File Size Comparison ===");
                Console.WriteLine($"Default layout size : {defaultInfo.Length:N0} bytes");
                Console.WriteLine($"BestFit layout size : {bestFitInfo.Length:N0} bytes");
                Console.WriteLine();
                Console.WriteLine("Open both HTML files in a browser to visually compare:");
                Console.WriteLine($"  • {defaultHtmlPath}");
                Console.WriteLine($"  • {bestFitHtmlPath}");
                Console.WriteLine();
                Console.WriteLine("Differences you may notice include:");
                Console.WriteLine("- Column widths adjusted to fit content more tightly in BestFit mode.");
                Console.WriteLine("- Merged cells and comments rendered with improved spacing.");
                Console.WriteLine("- Overall page layout may appear cleaner when PresentationPreference is true.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
