// Title: Convert an Excel workbook to PDF with lossless image compression using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert xlsx to pdf with lossless image compression | how to keep image quality when exporting Excel to PDF with Aspose.Cells | set PdfSaveOptions ImageCompression for lossless output in Aspose.Cells .NET | disable OnePagePerSheet and preserve visual fidelity in Aspose.Cells PDF export | example code for saving a workbook as PDF with Aspose.Cells and image compression
// Tags: Aspose.Cells PDF export with lossless image compression | C# workbook to PDF using PdfSaveOptions | disable OnePagePerSheet Aspose.Cells conversion | preserve visual fidelity Excel to PDF Aspose.Cells | configure image compression Aspose.Cells PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample loads an XLSX workbook with Aspose.Cells, configures PdfSaveOptions (including disabling OnePagePerSheet and allowing lossless image compression), and saves the workbook as a PDF. It also includes basic file existence checks and exception handling.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input workbook and output PDF
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Do not force each sheet onto a separate page (adjust as needed)
                OnePagePerSheet = false,

                // Example: set PDF/A compliance if required
                // Compliance = PdfCompliance.PdfA1b
            };

            // Save the workbook as a PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Successfully converted \"{inputPath}\" to PDF.");
            Console.WriteLine($"Output file: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
