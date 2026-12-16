// Title: Convert an HTML file to a compressed PDF with image resampling using Aspose.Cells for .NET (C#)
// Common Searches: c# convert html to pdf with image compression using Aspose.Cells | set jpeg quality and ppi in PdfSaveOptions for html to pdf conversion | asp.net reduce pdf file size when converting html with Aspose.Cells | apply Flate compression in Aspose.Cells PDF output example
// Tags: image resampling with PdfSaveOptions | set JPEG quality for PDF images Aspose.Cells | Flate compression for PDF output Aspose.Cells | C# workbook save as compressed PDF | reduce PDF size from HTML conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfConversion
{
    // The C# program loads an HTML file into an Aspose.Cells Workbook, configures PdfSaveOptions to resample images at 96 PPI with 50 % JPEG quality, applies Flate core compression, ensures the output directory exists, and saves the workbook as a compressed PDF.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input HTML file and output PDF file paths.
            // Adjust these paths as needed for your environment.
            string inputHtmlPath = "input.html";
            string outputPdfPath = "output.pdf";

            // Verify that the input HTML file exists.
            if (!File.Exists(inputHtmlPath))
            {
                Console.Error.WriteLine($"Error: The input HTML file \"{inputHtmlPath}\" was not found.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Configure PDF save options for high image compression.
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Desired PPI (pixels per inch) – lower values reduce image resolution.
                // JPEG quality – lower values increase compression (0‑100, where 0 is maximum compression).
                int desiredPpi = 96;      // Email‑quality resolution.
                int jpegQuality = 50;    // Moderate compression; adjust lower for smaller files.

                pdfSaveOptions.SetImageResample(desiredPpi, jpegQuality);

                // Enable PDF core compression (Flate) to further reduce file size.
                pdfSaveOptions.PdfCompression = PdfCompressionCore.Flate;

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a PDF file using the configured options.
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"HTML file \"{inputHtmlPath}\" successfully converted to PDF \"{outputPdfPath}\".");
                Console.WriteLine($"Image resample PPI: {desiredPpi}, JPEG quality: {jpegQuality}%.");
            }
            catch (Exception ex)
            {
                // Output detailed error information.
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
