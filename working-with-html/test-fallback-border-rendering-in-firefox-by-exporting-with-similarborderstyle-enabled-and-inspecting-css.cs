// Title: Enable SimilarBorderStyle in Aspose.Cells HTML export (C#) and check Firefox fallback border rendering
// Common Searches: how to enable SimilarBorderStyle in HtmlSaveOptions using Aspose.Cells for .NET | inspect generated CSS border rules after exporting Excel to HTML with Aspose.Cells | verify Firefox fallback border rendering for HTML files created by Aspose.Cells | use reflection to set HtmlSaveOptions properties in C# Aspose.Cells example | export workbook with thick cell borders to HTML and locate style.css with Aspose.Cells
// Tags: Aspose.Cells HTML export similarborderstyle | C# reflection set HtmlSaveOptions property | border CSS generation from Excel workbook | Firefox fallback border rendering HTML | presentationpreference option Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

// The sample creates a workbook, applies thick black borders to a range, attempts to enable the SimilarBorderStyle option on HtmlSaveOptions via reflection, sets PresentationPreference, saves the workbook as HTML, locates the generated CSS file, prints any CSS lines containing "border", and instructs the user to open the HTML in Firefox to verify fallback border rendering.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "TestSheet";

            // Populate some sample data
            worksheet.Cells["A1"].PutValue("Header");
            worksheet.Cells["A2"].PutValue("Row1Col1");
            worksheet.Cells["B2"].PutValue("Row1Col2");
            worksheet.Cells["A3"].PutValue("Row2Col1");
            worksheet.Cells["B3"].PutValue("Row2Col2");

            // Apply thick black borders to the range A1:B3
            Style borderStyle = workbook.CreateStyle();
            borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.TopBorder].Color = Color.Black;
            borderStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
            borderStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
            borderStyle.Borders[BorderType.RightBorder].Color = Color.Black;

            StyleFlag flag = new StyleFlag { All = true };
            worksheet.Cells.CreateRange("A1:B3").ApplyStyle(borderStyle, flag);

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

            // Attempt to enable SimilarBorderStyle via reflection if the property exists
            var similarBorderProp = typeof(HtmlSaveOptions).GetProperty("SimilarBorderStyle");
            if (similarBorderProp != null && similarBorderProp.CanWrite)
            {
                similarBorderProp.SetValue(htmlOptions, true);
                Console.WriteLine("SimilarBorderStyle enabled via reflection.");
            }
            else
            {
                Console.WriteLine("SimilarBorderStyle property not found on HtmlSaveOptions. Proceeding without it.");
            }

            // Prefer a more presentation‑friendly HTML output
            htmlOptions.PresentationPreference = true;

            // Save the workbook as HTML
            string htmlFileName = "FallbackBorderTest.html";
            workbook.Save(htmlFileName, htmlOptions);
            Console.WriteLine($"Workbook saved as HTML: {htmlFileName}");

            // Determine the folder that contains the generated CSS files
            string cssFolder = Path.GetFileNameWithoutExtension(htmlFileName) + "_files";
            string cssFilePath = Path.Combine(cssFolder, "style.css");

            // Some versions may generate a differently named CSS file; fallback to any .css file in the folder
            if (!File.Exists(cssFilePath) && Directory.Exists(cssFolder))
            {
                string[] cssFiles = Directory.GetFiles(cssFolder, "*.css");
                if (cssFiles.Length > 0)
                {
                    cssFilePath = cssFiles[0];
                }
            }

            // Inspect the CSS for border definitions
            if (File.Exists(cssFilePath))
            {
                Console.WriteLine($"CSS file located: {cssFilePath}");
                Console.WriteLine("---- Border‑related CSS rules ----");
                foreach (string line in File.ReadLines(cssFilePath))
                {
                    if (line.IndexOf("border", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Console.WriteLine(line.Trim());
                    }
                }
            }
            else
            {
                Console.WriteLine("CSS file not found. Unable to inspect border CSS.");
            }

            Console.WriteLine("Open the generated HTML file in Firefox to verify fallback border rendering.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
