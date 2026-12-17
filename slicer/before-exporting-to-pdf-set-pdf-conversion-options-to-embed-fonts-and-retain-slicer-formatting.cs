// Title: Embedding standard Windows fonts when saving an Excel workbook to PDF with Aspose.Cells for .NET (slicer formatting note)
// Common Searches: Aspose.Cells C# embed standard Windows fonts in PDF export | Save Excel workbook as PDF while preserving slicer appearance using Aspose.Cells .NET | PdfSaveOptions EmbedStandardWindowsFonts example in C# | Does Aspose.Cells support slicer formatting in PDF conversion | Configure PDF export options for Excel to PDF with Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions embed fonts | Excel to PDF conversion slicer preservation | C# embed standard Windows fonts PDF | Aspose.Cells slicer formatting PDF export | PdfSaveOptions EmbedStandardWindowsFonts C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, configures PdfSaveOptions to embed standard Windows fonts, notes that slicer formatting preservation is not supported in the current Aspose.Cells version, and saves the workbook as a PDF.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.pdf";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Configure PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Embed standard Windows fonts (required for PDF/A compliance).
                EmbedStandardWindowsFonts = true
                // Note: Slicer formatting and PDF compliance options are not available in this version of Aspose.Cells.
            };

            // Save the workbook as PDF with the configured options.
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully created at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while converting the workbook to PDF:");
            Console.WriteLine(ex.Message);
        }
    }
}
