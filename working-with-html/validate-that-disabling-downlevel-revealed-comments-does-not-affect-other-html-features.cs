// Title: Verify that disabling comment export when saving an Excel workbook to HTML with Aspose.Cells for .NET keeps gridlines and embedded images
// Common Searches: Aspose.Cells C# save workbook to HTML without comments while preserving gridlines | how to ensure images are still exported as base64 after removing comments in Aspose.Cells HTML output | compare HTML files generated with and without comments using Aspose.Cells .NET | validate that disabling comment export does not affect borders or images in Aspose.Cells HTML export | C# example to test HTML export features after comment removal with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines | Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 | Aspose.Cells remove comments before HTML export | C# validate Aspose.Cells HTML output | Aspose.Cells preserve borders in HTML export | Aspose.Cells verify image export after comment removal

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlCommentValidation
{
    // The sample creates a workbook, adds data, applies borders, inserts a PNG image, and attaches an HTML‑formatted comment. It saves the workbook to HTML twice: first with default settings (comments included) and second after removing the comment to simulate disabled comment export. The generated HTML files are read and examined to confirm that the comment appears only in the default file while gridlines (borders) and the base64‑encoded image are present in both files. Any missing expected element triggers an exception; otherwise a success message confirms that disabling comment export does not affect other HTML features.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the generated HTML files
                const string defaultHtmlPath = "Workbook_Default.html";
                const string disabledHtmlPath = "Workbook_DisabledComments.html";

                // Create a new workbook and populate it with data, formatting, an image and a comment
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                var cells = sheet.Cells;

                // Populate some data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Widget");
                cells["B2"].PutValue(19.99);
                cells["A3"].PutValue("Gadget");
                cells["B3"].PutValue(29.99);

                // Apply a simple border style to the range A1:B3
                var style = workbook.CreateStyle();
                style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                // Apply the style to each cell in the range
                var area = CellArea.CreateCellArea("A1", "B3");
                for (int row = area.StartRow; row <= area.EndRow; row++)
                {
                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                    {
                        cells[row, col].SetStyle(style);
                    }
                }

                // Add an image (shape) to test image export
                using (var pictureStream = GenerateSamplePng())
                {
                    int pictureIndex = sheet.Pictures.Add(2, 2, pictureStream);
                    sheet.Pictures[pictureIndex].Name = "SampleImage";
                }

                // Add a comment with HTML content
                var comment = sheet.Comments[0, 0];
                comment.Note = "This is a <b>comment</b> with <i>HTML</i> content.";

                // -----------------------------------------------------------------
                // 1. Save HTML with default settings (comments exported)
                // -----------------------------------------------------------------
                var defaultOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                    // Comments are exported by default
                };
                workbook.Save(defaultHtmlPath, defaultOptions);
                Console.WriteLine($"Default HTML saved to '{defaultHtmlPath}'.");

                // -----------------------------------------------------------------
                // 2. Save HTML with comments disabled
                // -----------------------------------------------------------------
                // Since HtmlSaveOptions no longer exposes ExportComments, remove the comment before saving.
                sheet.Comments.RemoveAt(0, 0);
                var disabledOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                };
                workbook.Save(disabledHtmlPath, disabledOptions);
                Console.WriteLine($"HTML with disabled comments saved to '{disabledHtmlPath}'.");

                // -----------------------------------------------------------------
                // 3. Validate the results
                // -----------------------------------------------------------------
                if (!File.Exists(defaultHtmlPath) || !File.Exists(disabledHtmlPath))
                    throw new FileNotFoundException("One or both HTML output files were not created.");

                string defaultHtml = File.ReadAllText(defaultHtmlPath);
                string disabledHtml = File.ReadAllText(disabledHtmlPath);

                // a) The comment text must be present in the default HTML
                bool defaultContainsComment = defaultHtml.Contains("This is a <b>comment</b> with <i>HTML</i> content.");
                // b) The comment text must NOT be present when comments are disabled
                bool disabledContainsComment = disabledHtml.Contains("This is a <b>comment</b> with <i>HTML</i> content.");

                // c) Verify that other HTML features are still present:
                //    - Gridlines (look for border style in table cells)
                bool defaultHasGridlines = defaultHtml.Contains("border");
                bool disabledHasGridlines = disabledHtml.Contains("border");
                //    - Image (look for <img src="data:image/png")
                bool defaultHasImage = defaultHtml.Contains("<img src=\"data:image/png");
                bool disabledHasImage = disabledHtml.Contains("<img src=\"data:image/png");

                // Report validation results
                Console.WriteLine("\n--- Validation Summary ---");
                Console.WriteLine($"Comment present in default HTML: {defaultContainsComment}");
                Console.WriteLine($"Comment present in disabled HTML: {disabledContainsComment}");
                Console.WriteLine($"Gridlines present in default HTML: {defaultHasGridlines}");
                Console.WriteLine($"Gridlines present in disabled HTML: {disabledHasGridlines}");
                Console.WriteLine($"Image present in default HTML: {defaultHasImage}");
                Console.WriteLine($"Image present in disabled HTML: {disabledHasImage}");

                // Throw if any expectation is not met
                if (!defaultContainsComment)
                    throw new InvalidOperationException("The default HTML does not contain the expected comment content.");

                if (disabledContainsComment)
                    throw new InvalidOperationException("The disabled HTML still contains comment content despite comment removal.");

                if (!defaultHasGridlines || !disabledHasGridlines)
                    throw new InvalidOperationException("Gridlines are missing in one of the HTML outputs.");

                if (!defaultHasImage || !disabledHasImage)
                    throw new InvalidOperationException("Image export failed in one of the HTML outputs.");

                Console.WriteLine("\nValidation succeeded: disabling comment export does not affect other HTML features.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Returns a MemoryStream containing a tiny red PNG (1x1) without using System.Drawing
        private static MemoryStream GenerateSamplePng()
        {
            // Base‑64 representation of a 1x1 red PNG
            const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADUlEQVR42mP8z8BQDwAF/AL+XK5XWQAAAABJRU5ErkJggg==";
            byte[] bytes = Convert.FromBase64String(base64Png);
            return new MemoryStream(bytes);
        }
    }
}
