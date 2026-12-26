using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace FallbackBorderRenderingTest
{
    class Program
    {
        static void Main(string[] args)
        {
            // Output HTML file path
            string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "fallback_border_test.html");

            // 1. Create a workbook and populate some data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Fill sample data
            cells["A1"].PutValue("Thin Border");
            cells["B1"].PutValue("Medium Border");
            cells["C1"].PutValue("Thick Border");
            cells["D1"].PutValue("Double Border");

            // Apply different border styles
            Style styleThin = workbook.CreateStyle();
            styleThin.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            styleThin.Borders[BorderType.BottomBorder].Color = Color.Black;
            cells["A1"].SetStyle(styleThin);

            Style styleMedium = workbook.CreateStyle();
            styleMedium.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Medium;
            styleMedium.Borders[BorderType.BottomBorder].Color = Color.Blue;
            cells["B1"].SetStyle(styleMedium);

            Style styleThick = workbook.CreateStyle();
            styleThick.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
            styleThick.Borders[BorderType.BottomBorder].Color = Color.Green;
            cells["C1"].SetStyle(styleThick);

            Style styleDouble = workbook.CreateStyle();
            styleDouble.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Double;
            styleDouble.Borders[BorderType.BottomBorder].Color = Color.Red;
            cells["D1"].SetStyle(styleDouble);

            // 2. Configure HTML save options (fallback border rendering is enabled by default)
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // SimilarBorderStyle property is not available in this version; fallback rendering works without it
                PresentationPreference = true // Make HTML presentation‑friendly
            };

            // 3. Save the workbook as HTML using the configured options.
            try
            {
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML file saved to: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving HTML: " + ex.Message);
                return;
            }

            // 4. Load the generated HTML and output a snippet to the console.
            try
            {
                if (File.Exists(outputHtmlPath))
                {
                    string htmlContent = File.ReadAllText(outputHtmlPath);
                    Console.WriteLine("\n--- Beginning of generated HTML (first 500 characters) ---\n");
                    Console.WriteLine(htmlContent.Substring(0, Math.Min(500, htmlContent.Length)));
                    Console.WriteLine("\n--- End of snippet ---\n");
                    Console.WriteLine("Open the HTML file in Safari to verify fallback border rendering.");
                }
                else
                {
                    Console.WriteLine("Generated HTML file not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while reading generated HTML: " + ex.Message);
            }
        }
    }
}