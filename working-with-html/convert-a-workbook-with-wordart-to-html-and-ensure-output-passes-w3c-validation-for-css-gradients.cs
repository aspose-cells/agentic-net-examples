using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing; // Required for Shape, PresetWordArtStyle

namespace WordArtToHtmlDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary workbook and final HTML output
            const string workbookPath = "WordArtDemo.xlsx";
            const string htmlOutputPath = "WordArtDemo.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add a WordArt shape
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                try
                {
                    // Add a WordArt shape (preset style, text, position and size)
                    // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                    Shape wordArt = sheet.Shapes.AddWordArt(
                        PresetWordArtStyle.WordArtStyle1,
                        "Aspose.Cells WordArt",
                        2,          // top row index
                        10,         // top offset in pixels
                        2,          // left column index
                        10,         // left offset in pixels
                        100,        // height in pixels
                        300);       // width in pixels

                    // Verify that the shape is indeed WordArt
                    Console.WriteLine($"Shape IsWordArt: {wordArt.IsWordArt}");
                }
                catch (Exception shapeEx)
                {
                    Console.WriteLine("Error adding WordArt shape:");
                    Console.WriteLine(shapeEx.Message);
                }

                // Save the workbook to a temporary file (illustrative)
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook with WordArt saved to '{workbookPath}'.");

                // ------------------------------------------------------------
                // 2. Convert the workbook to HTML
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export CSS separately is optional; using the correct property name
                    ExportWorksheetCSSSeparately = false,
                    ExportImagesAsBase64 = true
                };

                // Perform the conversion
                workbook.Save(htmlOutputPath, htmlOptions);
                Console.WriteLine($"Workbook converted to HTML at '{htmlOutputPath}'.");

                // ------------------------------------------------------------
                // 3. Quick sanity check – read the generated HTML and look for
                //    the presence of a linear‑gradient declaration.
                // ------------------------------------------------------------
                if (File.Exists(htmlOutputPath))
                {
                    try
                    {
                        string htmlContent = File.ReadAllText(htmlOutputPath);
                        if (htmlContent.Contains("linear-gradient"))
                        {
                            Console.WriteLine("Detected CSS linear‑gradient in the HTML output – likely W3C‑compliant.");
                        }
                        else
                        {
                            Console.WriteLine("No CSS gradient found in the HTML output. If gradients were expected, verify the source cells.");
                        }
                    }
                    catch (Exception readEx)
                    {
                        Console.WriteLine("Error reading the generated HTML file:");
                        Console.WriteLine(readEx.Message);
                    }
                }
                else
                {
                    Console.WriteLine($"HTML output file '{htmlOutputPath}' was not found.");
                }

                // ------------------------------------------------------------
                // 4. Inform the user that the HTML can now be validated with any
                //    W3C CSS validator (e.g., https://jigsaw.w3.org/css-validator/)
                // ------------------------------------------------------------
                Console.WriteLine("You can now run the generated HTML through the W3C CSS validator to confirm compliance.");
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