// Title: Generate a PDF/A‑1a file from an Excel workbook with all fonts embedded using Aspose.Cells for .NET (C#)
// Common Searches: how to save an Excel file as PDF/A-1a with embedded fonts using Aspose.Cells in C# | Aspose.Cells C# set PdfSaveOptions compliance to PdfA1a and embed all fonts | C# example converting .xlsx to PDF/A-1a ensuring font embedding with Aspose.Cells | embed standard Windows fonts when exporting Excel to PDF/A-1a with Aspose.Cells | Aspose.Cells PDF/A-1a compliance and font embedding settings for .NET
// Tags: Aspose.Cells PdfSaveOptions PdfA1a compliance | embed fonts Aspose.Cells PDF generation | Excel workbook to PDF/A-1a C# | EmbedStandardWindowsFonts Aspose.Cells setting | FontEmbeddingMode Aspose.Cells usage | PDF/A-1a export Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfA1aExample
{
    // The sample loads an Excel workbook, configures PdfSaveOptions to enforce PDF/A‑1a compliance and to embed all required fonts (using EmbedStandardWindowsFonts and optionally FontEmbeddingMode), then saves the workbook as a PDF/A‑1a document.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel file and output PDF file.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output_PDF_A1a.pdf";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set PDF/A‑1a compliance.
                    Compliance = PdfCompliance.PdfA1a,

                    // Ensure that all fonts are embedded.
                    // For PDF/A‑1a this is mandatory, but we set it explicitly.
                    EmbedStandardWindowsFonts = true,

                    // Some versions of Aspose.Cells expose a FontEmbeddingMode property.
                    // If available, embed all fonts; otherwise the default behavior for PDF/A‑1a already embeds them.
                    // Uncomment the following line if your SDK version supports it:
                    // FontEmbeddingMode = FontEmbeddingMode.EmbedAll
                };

                // Save the workbook as PDF/A‑1a.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF/A‑1a file successfully created at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred while converting the workbook to PDF/A‑1a:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
