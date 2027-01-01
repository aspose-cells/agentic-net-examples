// Title: Convert a workbook containing WordArt to HTML and minify the generated CSS with Aspose.Cells for .NET
// Common Searches: how to export a workbook with WordArt to HTML using Aspose.Cells C# | C# code to minify CSS files created by Aspose.Cells HtmlSaveOptions | locate and process the *_files folder after saving a workbook as HTML in Aspose.Cells | remove comments and whitespace from Aspose.Cells generated CSS with regex in .NET | optimize gradient fill CSS produced by WordArt HTML export
// Tags: Aspose.Cells export workbook with WordArt to HTML | C# regex based CSS minification | HtmlSaveOptions external CSS folder generation | processing Aspose.Cells *_files resources folder | optimizing gradient fill CSS from WordArt

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// The sample creates a Workbook, adds a WordArt shape, saves the workbook as HTML using HtmlSaveOptions (exporting only the active worksheet and generating an external *_files folder), then iterates over the produced CSS files, applying a Regex‑based MinifyCss method that strips comments, line breaks, tabs, extra spaces, and unnecessary whitespace before overwriting each file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and add a WordArt shape.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add a WordArt shape (preset style, text, position and size)
            // Parameters: style, text, topRow, top, leftColumn, left, height, width
            sheet.Shapes.AddWordArt(
                PresetWordArtStyle.WordArtStyle1,
                "Aspose.Cells WordArt",
                2,          // top row
                10,         // top offset (pixels)
                2,          // left column
                10,         // left offset (pixels)
                100,        // height (pixels)
                300);       // width (pixels)

            // -----------------------------------------------------------------
            // 2. Save the workbook as HTML.
            // -----------------------------------------------------------------
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlOutput");
            Directory.CreateDirectory(outputDir);

            string htmlFile = Path.Combine(outputDir, "WordArt.html");

            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportActiveWorksheetOnly = true,
                ExportImagesAsBase64 = false
            };

            workbook.Save(htmlFile, htmlOptions);
            Console.WriteLine($"Workbook saved as HTML to: {htmlFile}");

            // -----------------------------------------------------------------
            // 3. Locate the generated CSS file(s) and minify them.
            // -----------------------------------------------------------------
            // Aspose.Cells creates a sub‑folder named "<htmlFileName>_files"
            string resourcesFolder = Path.Combine(outputDir,
                Path.GetFileNameWithoutExtension(htmlFile) + "_files");

            if (!Directory.Exists(resourcesFolder))
            {
                Console.WriteLine("No resources folder found; CSS may be embedded in the HTML.");
                return;
            }

            string[] cssFiles = Directory.GetFiles(resourcesFolder, "*.css", SearchOption.TopDirectoryOnly);
            if (cssFiles.Length == 0)
            {
                Console.WriteLine("No CSS files were generated.");
                return;
            }

            foreach (string cssPath in cssFiles)
            {
                try
                {
                    Console.WriteLine($"Minifying CSS file: {cssPath}");
                    string originalCss = File.ReadAllText(cssPath, Encoding.UTF8);
                    string minifiedCss = MinifyCss(originalCss);
                    File.WriteAllText(cssPath, minifiedCss, Encoding.UTF8);
                    Console.WriteLine($"Minification complete. Original size: {originalCss.Length} bytes, Minified size: {minifiedCss.Length} bytes.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing CSS file '{cssPath}': {ex.Message}");
                }
            }

            Console.WriteLine("All CSS files have been minified.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }

    private static string MinifyCss(string css)
    {
        if (string.IsNullOrEmpty(css))
            return css;

        // Remove comments
        string result = Regex.Replace(css, @"/\*[^*]*\*+([^/*][^*]*\*+)*/", string.Empty);

        // Remove line breaks and tabs
        result = result.Replace("\r", "").Replace("\n", "").Replace("\t", "");

        // Collapse multiple spaces into one
        result = Regex.Replace(result, @"\s+", " ");

        // Remove spaces around symbols
        string[] symbols = { "{", "}", ":", ";", ",", ">", "=" };
        foreach (var s in symbols)
        {
            result = Regex.Replace(result, $@"\s*\{Regex.Escape(s)}\s*", s);
        }

        // Trim leading/trailing whitespace
        return result.Trim();
    }
}
