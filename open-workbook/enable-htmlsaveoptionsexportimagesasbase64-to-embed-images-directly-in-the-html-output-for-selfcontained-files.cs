// Title: Export an Excel workbook to a self‑contained HTML file with images embedded as Base64 using Aspose.Cells for .NET
// Common Searches: how to save an Aspose.Cells workbook as HTML with images encoded in Base64 C# | Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 example | generate self‑contained HTML from Excel using Aspose.Cells .NET | embed worksheet picture as Base64 in HTML output with Aspose.Cells | export only active worksheet to HTML with grid lines using Aspose.Cells
// Tags: HtmlSaveOptions ExportImagesAsBase64 | self-contained HTML export Aspose.Cells | embed worksheet images Base64 | export active worksheet only HTML Aspose.Cells | include grid lines in HTML export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsHtmlExport
{
    // The sample creates a workbook, adds data and a tiny PNG image, configures HtmlSaveOptions to embed images as Base64, keep grid lines, and export only the active sheet, then saves the result as a self‑contained HTML file while handling potential errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string htmlOutputPath = "WorkbookWithImage.html";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add some sample data to the worksheet
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Widget");
            sheet.Cells["B2"].PutValue(19.99);
            sheet.Cells["A3"].PutValue("Gadget");
            sheet.Cells["B3"].PutValue(29.99);

            // Create a tiny PNG image (1x1 pixel) from a Base64 string
            // This avoids the need for System.Drawing which may be unavailable on some platforms
            const string pngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
            byte[] pngBytes = Convert.FromBase64String(pngBase64);

            // Insert the image into the worksheet at cell C1 (row 0, column 2)
            using (MemoryStream imgStream = new MemoryStream(pngBytes))
            {
                sheet.Pictures.Add(0, 2, imgStream);
            }

            // Configure HTML save options to embed images as Base64
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportImagesAsBase64 = true,          // Embed images directly in HTML
                ExportGridLines = true,               // Keep grid lines visible
                ExportActiveWorksheetOnly = true      // Export only the active sheet
            };

            try
            {
                // Save the workbook as a self‑contained HTML file
                workbook.Save(htmlOutputPath, htmlOptions);
                Console.WriteLine($"HTML file saved successfully to '{Path.GetFullPath(htmlOutputPath)}'.");
                Console.WriteLine("Images are embedded as Base64 strings, making the file self‑contained.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during the save operation
                Console.WriteLine("An error occurred while saving the HTML file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
