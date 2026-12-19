// Title: Set HtmlSaveOptions.DefaultFontName to "Courier New" for HTML export and verify fallback font in Aspose.Cells C#
// Common Searches: Aspose.Cells C# set default font for HTML export | How to configure HtmlSaveOptions.DefaultFontName to use Courier New | Validate that the fallback font appears in the generated HTML from Aspose.Cells | C# regex to check font-family value in Aspose.Cells HTML output | Export workbook to HTML with a custom default font when original font is missing
// Tags: HtmlSaveOptions default font configuration | HTML export fallback font Aspose.Cells | C# verify font-family in generated HTML | Aspose.Cells missing font handling | Export workbook to HTML with custom default font | Regex validation of CSS font-family

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsHtmlDefaultFontDemo
{
    // The example creates a workbook, applies a style with a non‑existent font, sets HtmlSaveOptions.DefaultFontName to "Courier New", saves the workbook as HTML, and then reads the output file to confirm via a regular expression that the generated CSS contains the fallback font-family.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string htmlPath = "output.html";

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and add sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Put some text into a cell
                Cell cell = sheet.Cells["A1"];
                cell.PutValue("This text uses a missing font and should fall back to the default font.");

                // Apply a style that references a non‑existent font
                Style style = workbook.CreateStyle();
                style.Font.Name = "NonExistingFont";   // Intentionally wrong font name
                style.Font.Size = 12;
                cell.SetStyle(style);

                // -------------------------------------------------
                // 2. Configure HtmlSaveOptions with a default font
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // The font that Aspose.Cells will use when the original font cannot be found
                    DefaultFontName = "Courier New",

                    // Optional: embed images as Base64 to keep the example self‑contained
                    ExportImagesAsBase64 = true,

                    // Keep the HTML tidy for easier verification
                    ExportWorksheetCSSSeparately = false
                };

                // -------------------------------------------------
                // 3. Save the workbook as HTML
                // -------------------------------------------------
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved to HTML file: {htmlPath}");

                // -------------------------------------------------
                // 4. Verify that the fallback font appears in the HTML
                // -------------------------------------------------
                if (File.Exists(htmlPath))
                {
                    string htmlContent;
                    try
                    {
                        htmlContent = File.ReadAllText(htmlPath, Encoding.UTF8);
                    }
                    catch (Exception readEx)
                    {
                        Console.WriteLine("Failed to read the generated HTML file:");
                        Console.WriteLine(readEx.Message);
                        return;
                    }

                    // Look for a CSS rule that sets the font-family to Courier New.
                    // Aspose.Cells writes the font name inside single or double quotes.
                    bool fallbackFound = Regex.IsMatch(
                        htmlContent,
                        @"font-family\s*:\s*['""]?Courier New['""]?",
                        RegexOptions.IgnoreCase);

                    if (fallbackFound)
                    {
                        Console.WriteLine("Verification succeeded: The default font 'Courier New' is present in the generated HTML.");
                    }
                    else
                    {
                        Console.WriteLine("Verification failed: The default font 'Courier New' was NOT found in the generated HTML.");
                    }
                }
                else
                {
                    Console.WriteLine($"Error: The HTML file '{htmlPath}' was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
