// Title: Generate a PDF from an HTML string in memory with embedded Windows fonts using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert HTML string to PDF with embedded fonts | Load HTML from a MemoryStream into a Workbook and save as PDF with font embedding | Embedding Arial and Times New Roman in PDF generated from HTML using Aspose.Cells | C# create PDF from HTML content without writing a temporary file using Aspose.Cells | PdfSaveOptions EmbedStandardWindowsFonts usage example in Aspose.Cells .NET
// Tags: load HTML from MemoryStream into Workbook | convert Workbook to PDF with embedded fonts | Aspose.Cells PDF font embedding | C# HTML to PDF conversion using Aspose.Cells | PdfSaveOptions embed standard Windows fonts

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfWithEmbeddedFonts
{
    // The sample creates a UTF‑8 MemoryStream from an HTML string, loads it into an Aspose.Cells Workbook with LoadOptions set to HTML, configures PdfSaveOptions to embed standard Windows fonts, and saves the workbook as a PDF, ensuring fonts like Arial and Times New Roman are embedded.
    class Program
    {
        static void Main(string[] args)
        {
            // HTML content to be loaded. This can be any valid HTML string.
            string htmlContent = @"
                <html>
                    <head>
                        <style>
                            h1 { font-family: 'Arial', sans-serif; }
                            p  { font-family: 'Times New Roman', serif; }
                        </style>
                    </head>
                    <body>
                        <h1>Hello, Aspose.Cells!</h1>
                        <p>This paragraph uses Times New Roman.</p>
                    </body>
                </html>";

            // Convert the HTML into a UTF‑8 byte array and wrap it in a MemoryStream.
            byte[] htmlBytes = Encoding.UTF8.GetBytes(htmlContent);
            using (MemoryStream htmlStream = new MemoryStream(htmlBytes))
            {
                try
                {
                    // Load the HTML into a Workbook.
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                    Workbook workbook = new Workbook(htmlStream, loadOptions);

                    // Configure PDF save options to embed fonts.
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Embed standard Windows fonts (Arial, Times New Roman, etc.).
                        EmbedStandardWindowsFonts = true
                    };

                    // Define the output PDF file path.
                    string outputPdfPath = Path.Combine(Directory.GetCurrentDirectory(), "HtmlExported.pdf");

                    // Ensure the output directory exists.
                    string outputDir = Path.GetDirectoryName(outputPdfPath);
                    if (!Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the workbook as PDF with the specified options.
                    workbook.Save(outputPdfPath, pdfOptions);

                    Console.WriteLine($"PDF successfully created at: {outputPdfPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("An error occurred while converting HTML to PDF:");
                    Console.WriteLine(ex.Message);
                }
            }
        }
    }
}
