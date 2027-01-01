// Title: How to set a custom gradient angle for WordArt and preserve it in the generated HTML/CSS using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export WordArt with a specific gradient angle to HTML | set linear‑gradient direction for a WordArt shape before saving workbook as HTML | preserve WordArt fill gradient angle in the CSS produced by Aspose.Cells HTML conversion | C# example to customize WordArt gradient angle and verify CSS output with Aspose.Cells | why is the GradientAngle property unavailable for WordArt in Aspose.Cells API
// Tags: Aspose.Cells WordArt gradient angle customization | HTML export linear‑gradient CSS from WordArt | C# FillFormat SetTwoColorGradient WordArt shape | missing GradientAngle property in Aspose.Cells | preserve WordArt fill properties during HTML conversion

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtGradientHtmlDemo
{
    // The example creates a workbook, adds a WordArt shape, applies a two‑color horizontal gradient via FillFormat.SetTwoColorGradient, notes that the GradientAngle property is not exposed in the current Aspose.Cells API, saves the workbook as HTML (and XLSX), and reads the generated CSS to show any linear‑gradient rules that represent the WordArt fill.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookPath = "WordArtGradientDemo.xlsx";
            const string htmlPath = "WordArtGradientDemo.html";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Add a WordArt shape
                // Parameters: style, text, topRow, top, leftColumn, left, height, width
                Shape wordArt = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Gradient WordArt",
                    2,      // top row index
                    20,    // top offset (pixels)
                    2,      // left column index
                    20,    // left offset (pixels)
                    100,   // height (pixels)
                    400);  // width (pixels)

                // 3. Apply a two‑color gradient fill
                if (wordArt.IsWordArt)
                {
                    try
                    {
                        // Use the Fill property (returns FillFormat)
                        FillFormat fill = wordArt.Fill;

                        // Set a two‑color gradient.
                        // The overload requires a variant parameter; using 0 for default.
                        fill.SetTwoColorGradient(
                            Color.FromArgb(255, 255, 0, 0), // Red
                            Color.FromArgb(255, 0, 0, 255), // Blue
                            GradientStyleType.Horizontal,
                            0); // variant (default)

                        // Note: GradientAngle property is not available in the current API version.
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Failed to apply gradient to WordArt: " + ex.Message);
                    }
                }
                else
                {
                    Console.WriteLine("The created shape is not recognized as WordArt.");
                }

                // 4. Save the workbook as HTML and XLSX
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();
                workbook.Save(htmlPath, htmlOptions);
                workbook.Save(workbookPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to: {Path.GetFullPath(workbookPath)}");
                Console.WriteLine($"HTML saved to: {Path.GetFullPath(htmlPath)}");

                // 5. Attempt to read a separate CSS file (if generated) and display gradient rules
                string cssPath = Path.ChangeExtension(htmlPath, ".css");
                if (File.Exists(cssPath))
                {
                    string cssContent = File.ReadAllText(cssPath);
                    Console.WriteLine("\n--- Extracted CSS (excerpt) ---");
                    string[] lines = cssContent.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string line in lines)
                    {
                        if (line.Contains("background") && line.Contains("linear-gradient"))
                        {
                            Console.WriteLine(line.Trim());
                        }
                    }
                }
                else
                {
                    Console.WriteLine("CSS file not found; gradient may be embedded directly in the HTML.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
