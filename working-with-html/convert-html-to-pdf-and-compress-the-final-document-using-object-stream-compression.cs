// Title: Convert HTML to a compressed PDF with Aspose.Cells for .NET using Flate object stream compression
// Common Searches: c# Aspose.Cells convert html file to pdf with flate compression | how to enable object stream compression when saving pdf from html workbook in .NET | Aspose.Cells PdfSaveOptions PdfCompressionCore.Flate example for html to pdf | saving html workbook as single-page pdf using Aspose.Cells C# | reduce pdf file size after converting html using Aspose.Cells compression options
// Tags: Aspose.Cells HTML to PDF conversion | PdfSaveOptions Flate compression | LoadOptions LoadFormat.Html workbook loading | OnePagePerSheet PDF generation | PDF file size reduction Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfCompressionDemo
{
    // This C# example loads an HTML file into an Aspose.Cells Workbook with LoadOptions set to LoadFormat.Html, configures PdfSaveOptions to use PdfCompressionCore.Flate for object stream compression (and optionally OnePagePerSheet), saves the workbook as a compressed PDF, and reports the resulting file size while handling potential errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input HTML file and the output PDF file.
            // Adjust these paths as needed for your environment.
            string htmlFilePath = "input.html";
            string pdfFilePath = "output_compressed.pdf";

            // Verify that the input HTML file exists.
            if (!File.Exists(htmlFilePath))
            {
                Console.WriteLine($"Error: The HTML file \"{htmlFilePath}\" was not found.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook.
                // LoadOptions with LoadFormat.Html tells Aspose.Cells to treat the source as HTML.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(htmlFilePath, loadOptions);

                // Configure PDF save options.
                // PdfCompressionCore.Flate enables object stream compression (Flate compression).
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    PdfCompression = PdfCompressionCore.Flate, // Set compression type
                    OnePagePerSheet = true                     // Optional: one PDF page per worksheet
                };

                // Save the workbook as a compressed PDF.
                workbook.Save(pdfFilePath, pdfSaveOptions);

                Console.WriteLine($"HTML file \"{htmlFilePath}\" has been successfully converted to a compressed PDF:");
                Console.WriteLine($"   {pdfFilePath}");
                Console.WriteLine($"File size after compression: {new FileInfo(pdfFilePath).Length} bytes");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion or compression:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
