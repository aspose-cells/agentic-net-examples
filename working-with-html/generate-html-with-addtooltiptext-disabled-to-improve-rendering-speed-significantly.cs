// Title: Export an Aspose.Cells workbook to HTML in C# with AddTooltipText disabled for faster rendering
// Common Searches: C# Aspose.Cells export workbook to HTML without tooltips | How to turn off AddTooltipText in HtmlSaveOptions for faster HTML output | Aspose.Cells HTML export performance tips disabling cell comments | Save only active worksheet as HTML using Aspose.Cells C# | Reduce HTML size by hiding grid lines in Aspose.Cells export
// Tags: Aspose.Cells HtmlSaveOptions disable tooltips | C# export workbook to HTML without comments | Aspose.Cells improve HTML export speed | export active worksheet only as HTML Aspose.Cells | hide grid lines in Aspose.Cells HTML output

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example creates a workbook, adds sample data and a comment, then saves it as an HTML file using HtmlSaveOptions with AddTooltipText set to false, grid lines hidden, images embedded as Base64, and only the active worksheet exported, resulting in significantly faster HTML rendering.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.99);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(0.79);

                // Add a comment to cell A2 (will be omitted in HTML because tooltips are disabled)
                int commentIndex = sheet.Comments.Add("A2");
                Comment comment = sheet.Comments[commentIndex];
                comment.Note = "Fresh and crispy apples";

                // Configure HTML save options
                HtmlSaveOptions saveOptions = new HtmlSaveOptions
                {
                    // Disable tooltip text (comments) to improve rendering speed
                    AddTooltipText = false,
                    // Optional: reduce output size further
                    ExportGridLines = false,
                    ExportImagesAsBase64 = true,
                    ExportActiveWorksheetOnly = true
                };

                // Define output file path
                string outputPath = "ExportedWorkbook.html";

                // Save the workbook as HTML with the configured options
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"HTML file saved successfully to '{outputPath}'.");
                Console.WriteLine("AddTooltipText was disabled to improve rendering speed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during HTML export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
