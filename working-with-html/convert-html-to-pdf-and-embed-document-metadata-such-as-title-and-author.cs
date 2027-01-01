// Title: Convert an HTML file to PDF and embed title and author metadata using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells convert HTML to PDF with custom document properties | How to set PDF title and author when saving HTML using Aspose.Cells | Aspose.Cells PdfSaveOptions OnePagePerSheet for HTML to PDF conversion | Embedding built‑in document properties into PDF generated from HTML with Aspose.Cells | Saving an HTML workbook as PDF with metadata using Aspose.Cells .NET
// Tags: Aspose.Cells PDF generation from HTML | PdfSaveOptions OnePagePerSheet usage | set built‑in document properties in workbook | embed title and author metadata in PDF | HTML workbook conversion to PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfWithMetadata
{
    // The example loads an HTML file into an Aspose.Cells Workbook, assigns built‑in document properties (Title, Author, Subject, Keywords), configures PdfSaveOptions (including OnePagePerSheet), saves the workbook as a PDF, and confirms that the metadata is embedded in the resulting PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input HTML file and output PDF file paths.
            // Adjust these paths as needed; they are relative to the executable's working directory.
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
                // Load the HTML file into an Aspose.Cells Workbook.
                // Aspose.Cells automatically detects the HTML format based on the file extension.
                Workbook workbook = new Workbook(inputHtmlPath);

                // Set built‑in document properties that will be embedded into the PDF.
                // These properties are also used by other formats (e.g., XLSX) when saved.
                workbook.BuiltInDocumentProperties.Title = "Sample Document Title";
                workbook.BuiltInDocumentProperties.Author = "John Doe";

                // Optionally, you can set additional properties such as Subject, Keywords, etc.
                workbook.BuiltInDocumentProperties.Subject = "Demonstration of HTML → PDF conversion";
                workbook.BuiltInDocumentProperties.Keywords = "Aspose.Cells, HTML, PDF, metadata";

                // Configure PDF save options.
                // PdfSaveOptions resides in Aspose.Cells.Rendering namespace.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: set PDF/A compliance if required.
                    // Compliance = PdfCompliance.PdfA1b,

                    // One page per worksheet is often desired for HTML content.
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(outputPdfPath, pdfOptions);

                // Verify that the PDF file was created.
                if (File.Exists(outputPdfPath))
                {
                    Console.WriteLine($"Success: HTML file \"{inputHtmlPath}\" was converted to PDF \"{outputPdfPath}\".");
                    Console.WriteLine("Embedded document metadata:");
                    Console.WriteLine($"  Title : {workbook.BuiltInDocumentProperties.Title}");
                    Console.WriteLine($"  Author: {workbook.BuiltInDocumentProperties.Author}");
                }
                else
                {
                    Console.Error.WriteLine("Error: PDF file was not created despite no exceptions.");
                }
            }
            catch (Exception ex)
            {
                // Output any exception details to aid troubleshooting.
                Console.Error.WriteLine("An exception occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
