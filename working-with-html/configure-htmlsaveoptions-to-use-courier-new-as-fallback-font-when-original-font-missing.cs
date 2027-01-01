using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsHtmlFallbackFontDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine the source workbook.
            //    If a file path is supplied as the first argument, use it.
            //    Otherwise, create a simple workbook in memory.
            // ------------------------------------------------------------
            Workbook workbook;
            string sourcePath = args.Length > 0 ? args[0] : string.Empty;

            if (!string.IsNullOrEmpty(sourcePath) && File.Exists(sourcePath))
            {
                try
                {
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{sourcePath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a demo workbook with a font that is unlikely to be present.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Demo";

                // Use a non‑existent font name to force the fallback.
                Style style = workbook.CreateStyle();
                style.Font.Name = "NonExistentFont";
                style.Font.Size = 14;

                // Apply the style to a cell.
                Cell cell = ws.Cells["A1"];
                cell.PutValue("Text rendered with fallback font");
                cell.SetStyle(style);

                Console.WriteLine("Created an in‑memory workbook with a missing font.");
            }

            // ------------------------------------------------------------
            // 2. Configure HtmlSaveOptions.
            //    - DefaultFontName: the fallback font used when the original
            //      font cannot be resolved.
            //    - ExportImagesAsBase64: embed images directly in HTML.
            //    - ExportGridLines: optional, just for demonstration.
            // ------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // When the original font ("NonExistentFont") is missing,
                // Aspose.Cells will render the text using "Courier New".
                DefaultFontName = "Courier New",

                // Optional settings to make the output self‑contained.
                ExportImagesAsBase64 = true,
                ExportGridLines = true,

                // Ensure the HTML is saved in UTF‑8 encoding.
                Encoding = Encoding.UTF8
            };

            // ------------------------------------------------------------
            // 3. Save the workbook as HTML.
            // ------------------------------------------------------------
            string outputPath = "output.html";

            try
            {
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully saved as HTML to \"{outputPath}\".");
                Console.WriteLine("Open the file in a browser to verify that \"Courier New\" is used for the text.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during HTML export: {ex.Message}");
            }
        }
    }
}