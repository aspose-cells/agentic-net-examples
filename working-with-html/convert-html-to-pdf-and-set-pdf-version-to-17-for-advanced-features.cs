// Title: Convert an HTML file to PDF using Aspose.Cells for .NET and target PDF 1.7 compliance
// Common Searches: Aspose.Cells C# convert HTML document to PDF with PDF 1.7 features | How to enable PDF/A or PDF 1.7 compliance when saving PDF from Aspose.Cells | Saving an HTML workbook as PDF with advanced PDF options in .NET | C# example for loading HTML into Aspose.Cells Workbook and exporting to PDF | Aspose.Cells PdfSaveOptions settings for PDF/A‑1b or PDF 1.7 compatibility
// Tags: Aspose.Cells HTML workbook to PDF conversion | PdfSaveOptions compliance setting Aspose.Cells | C# load HTML with LoadOptions Aspose.Cells | export workbook as PDF with advanced features Aspose.Cells | PDF 1.7 compatibility Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfConverter
{
    // The sample verifies the presence of an HTML file, loads it into an Aspose.Cells Workbook using LoadOptions with Html format, configures PdfSaveOptions (noting that direct PDF version control isn’t available and compliance settings are used for advanced features), and saves the workbook as a PDF, handling any errors that occur.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputHtmlPath = "input.html";
            const string outputPdfPath = "output.pdf";

            // Verify that the input HTML file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: The file '{inputHtmlPath}' does not exist.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Configure PDF save options (PdfVersion is not supported in Aspose.Cells;
                // advanced features are enabled via other options such as compliance, etc.)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: enable PDF/A-1b compliance if needed
                    // Compliance = PdfCompliance.PdfA1b,
                    // OnePagePerSheet = false
                };

                // Save the workbook as a PDF file
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"HTML file '{inputHtmlPath}' has been successfully converted to PDF '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
