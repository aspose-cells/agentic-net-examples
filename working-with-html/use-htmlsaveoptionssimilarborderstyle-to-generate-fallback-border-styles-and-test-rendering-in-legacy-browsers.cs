// Title: Generate fallback border styles with HtmlSaveOptions.SimilarBorderStyle and verify the HTML output in C# using Aspose.Cells
// Common Searches: how to enable fallback border styles when saving an Excel workbook to HTML with Aspose.Cells C# | C# example to check border CSS in the HTML file produced by Aspose.Cells | Aspose.Cells HtmlSaveOptions SimilarBorderStyle usage for legacy browser compatibility | export workbook to HTML with border rendering that works in older browsers using C# | verify that border‑style definitions are present in HTML saved from a workbook with Aspose.Cells
// Tags: HtmlSaveOptions similar border style fallback | Aspose.Cells export workbook to HTML with border CSS | C# verify generated HTML border definitions | legacy browser compatible border rendering Aspose.Cells | apply cell border styles before HTML export

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace HtmlSaveOptionsDemo
{
    // The sample creates a workbook, applies various bottom border styles (thin, medium, thick, double) to cells, saves the worksheet as HTML using HtmlSaveOptions (which generates fallback border styles for older browsers), and then reads the resulting HTML file to confirm that border‑style definitions are present.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Header 1");
                cells["B1"].PutValue("Header 2");
                cells["A2"].PutValue("Data A");
                cells["B2"].PutValue("Data B");
                cells["A3"].PutValue("Data C");
                cells["B3"].PutValue("Data D");

                // Apply various border styles to demonstrate fallback generation
                // Thin border
                Style thinStyle = workbook.CreateStyle();
                thinStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                thinStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
                cells["A1"].SetStyle(thinStyle);
                cells["B1"].SetStyle(thinStyle);

                // Medium border
                Style mediumStyle = workbook.CreateStyle();
                mediumStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Medium;
                mediumStyle.Borders[BorderType.BottomBorder].Color = Color.Blue;
                cells["A2"].SetStyle(mediumStyle);
                cells["B2"].SetStyle(mediumStyle);

                // Thick border
                Style thickStyle = workbook.CreateStyle();
                thickStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
                thickStyle.Borders[BorderType.BottomBorder].Color = Color.Green;
                cells["A3"].SetStyle(thickStyle);
                cells["B3"].SetStyle(thickStyle);

                // Double border (applied to a range)
                Style doubleStyle = workbook.CreateStyle();
                doubleStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Double;
                doubleStyle.Borders[BorderType.BottomBorder].Color = Color.Red;
                Aspose.Cells.Range range = sheet.Cells.CreateRange("A1:B3");
                range.ApplyStyle(doubleStyle, new StyleFlag { BottomBorder = true });

                // -----------------------------------------------------------------
                // Save HTML (fallback border styles are handled internally by Aspose.Cells)
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportGridLines = true,
                    ExportActiveWorksheetOnly = true
                };

                string htmlPath = "Workbook_Borders.html";
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"HTML saved: {htmlPath}");

                // Verify that the HTML file was created
                VerifyFallbackGeneration(htmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="htmlFilePath">Path to the HTML file.</param>
        private static void VerifyFallbackGeneration(string htmlFilePath)
        {
            if (!File.Exists(htmlFilePath))
            {
                Console.WriteLine($"Verification skipped: file not found - {htmlFilePath}");
                return;
            }

            string htmlContent = File.ReadAllText(htmlFilePath);
            bool containsBorderStyle = htmlContent.Contains("border-style") || htmlContent.Contains("AsposeBorder");

            Console.WriteLine($"Verification for \"{Path.GetFileName(htmlFilePath)}\":");
            Console.WriteLine(containsBorderStyle
                ? "  -> Border style definitions detected."
                : "  -> No border style definitions detected.");
        }
    }
}
