// Title: Convert HTML with embedded base64 images to a high‑resolution PDF using Aspose.Cells for .NET
// Common Searches: C# convert HTML file containing base64 encoded images to PDF with Aspose.Cells | preserve original image resolution when exporting HTML to PDF using Aspose.Cells .NET | Aspose.Cells HtmlLoadOptions handling of base64 images in C# | set PdfSaveOptions to keep layout while converting HTML to PDF in Aspose.Cells | how to load HTML with embedded base64 pictures as shapes in Aspose.Cells workbook
// Tags: Aspose.Cells HtmlLoadOptions base64 image import | C# HTML to PDF conversion using Aspose.Cells | maintain image fidelity Aspose.Cells PDF export | PdfSaveOptions OnePagePerSheet false layout | embedded base64 images as shapes in Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace HtmlBase64ToPdf
{
    // The example loads an HTML file with embedded base64 images into an Aspose.Cells Workbook using HtmlLoadOptions, which imports the images as shapes preserving their original pixel data, then saves the workbook to PDF with PdfSaveOptions (OnePagePerSheet = false) to retain layout and high‑resolution images.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine input and output file names.
            // -----------------------------------------------------------------
            string inputHtmlPath;
            string outputPdfPath;

            if (args.Length >= 2)
            {
                inputHtmlPath = args[0];
                outputPdfPath = args[1];
            }
            else
            {
                // Default file names – adjust as needed.
                inputHtmlPath = "input.html";
                outputPdfPath = "output.pdf";
                Console.WriteLine("Usage: HtmlBase64ToPdf <inputHtmlPath> <outputPdfPath>");
                Console.WriteLine($"No arguments supplied – using defaults:\n  Input : {inputHtmlPath}\n  Output: {outputPdfPath}");
            }

            // Validate input file existence.
            if (!File.Exists(inputHtmlPath))
            {
                Console.Error.WriteLine($"Error: The HTML file \"{inputHtmlPath}\" does not exist.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 2. Load the HTML into a Workbook.
                //    HtmlLoadOptions ensures that images (including base64) are
                //    imported as shapes, preserving their original pixel data.
                // -----------------------------------------------------------------
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                // The default behavior already converts images to shapes,
                // so no explicit property is required.

                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);
                Console.WriteLine("HTML file loaded successfully.");

                // -----------------------------------------------------------------
                // 3. Configure PDF save options.
                //    - OnePagePerSheet: false to keep original layout.
                //    - Compliance: optional, e.g., PdfA1b for archival.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep the worksheet layout as‑is.
                    OnePagePerSheet = false

                    // Optional: set PDF/A compliance if required.
                    // Compliance = PdfCompliance.PdfA1b
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF using the configured options.
                // -----------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully created at \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
