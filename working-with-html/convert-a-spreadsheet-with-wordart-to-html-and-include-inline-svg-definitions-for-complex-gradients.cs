// Title: Convert an Excel workbook with WordArt to self‑contained HTML that includes inline SVG gradient definitions using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet containing WordArt to HTML with embedded SVG gradients | How to include inline SVG gradient definitions when saving Excel as HTML using Aspose.Cells | Generate self‑contained HTML from Excel while preserving WordArt styling and gradients in .NET | C# code to detect WordArt shapes and export them as SVG in HTML output with Aspose.Cells | Save Excel file as HTML with base64 images and SVG gradients using Aspose.Cells SaveOptions
// Tags: HtmlSaveOptions ExportImagesAsBase64 Aspose.Cells | WordArt shape detection Aspose.Cells C# | inline SVG gradient export Excel to HTML | self-contained HTML generation Aspose.Cells | preserve WordArt styling in HTML conversion

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtToHtmlWithSvg
{
    // The example loads an Excel workbook, optionally logs any WordArt shapes, configures HtmlSaveOptions to embed images as base64 and keep CSS inline, saves the workbook as a single HTML file, and verifies that the output contains <svg> elements with gradient definitions, producing a self‑contained HTML document that retains WordArt visual effects.
    class Program
    {
        static void Main(string[] args)
        {
            const string sourceFile = "WordArtSample.xlsx";
            const string htmlOutput = "WordArtOutput.html";

            // Verify source file exists
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Error: Source file \"{sourceFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourceFile);

                // OPTIONAL: Detect WordArt shapes
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Shape shape in sheet.Shapes)
                    {
                        if (shape.IsWordArt)
                        {
                            Console.WriteLine($"Found WordArt on sheet \"{sheet.Name}\" with text: \"{shape.Text}\"");
                        }
                    }
                }

                // Configure HTML save options (default options are sufficient for SVG export)
                HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export images as base64 to keep the HTML self‑contained
                    ExportImagesAsBase64 = true,
                    // Do not separate CSS files
                    ExportWorksheetCSSSeparately = false
                };

                // Save as HTML
                workbook.Save(htmlOutput, saveOptions);
                Console.WriteLine($"HTML file \"{htmlOutput}\" generated successfully.");

                // Verify HTML content (if file was created)
                if (File.Exists(htmlOutput))
                {
                    try
                    {
                        string htmlContent = File.ReadAllText(htmlOutput);
                        bool containsSvgTag = htmlContent.Contains("<svg");
                        bool containsGradient = htmlContent.Contains("<linearGradient") || htmlContent.Contains("<radialGradient");

                        Console.WriteLine($"Contains <svg> tag: {containsSvgTag}");
                        Console.WriteLine($"Contains gradient definitions: {containsGradient}");
                    }
                    catch (Exception readEx)
                    {
                        Console.WriteLine("Error reading generated HTML file:");
                        Console.WriteLine(readEx.Message);
                    }
                }
                else
                {
                    Console.WriteLine($"Error: Generated HTML file \"{htmlOutput}\" not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
