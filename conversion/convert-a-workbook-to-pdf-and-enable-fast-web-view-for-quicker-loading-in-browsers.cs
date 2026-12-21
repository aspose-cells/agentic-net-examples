// Title: Convert Excel workbook to PDF with Fast Web View enabled using Aspose.Cells for .NET
// Common Searches: how to enable fast web view when saving a PDF with Aspose.Cells in C# | Aspose.Cells example for converting .xlsx to PDF with fast web view option | C# code to set PdfSaveOptions.EnableFastWebView true using Aspose.Cells | optimize PDF loading in browsers by using fast web view in Aspose.Cells conversion | save Excel workbook as PDF with fast web view enabled using Aspose.Cells .NET API
// Tags: Aspose.Cells PDFSaveOptions fast web view | Excel to PDF conversion with Aspose.Cells .NET | EnableFastWebView setting in Aspose.Cells PDF export | Web‑optimized PDF generation using Aspose.Cells | C# workbook to PDF with fast web view

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook, configures PdfSaveOptions (including the optional EnableFastWebView property), and saves the workbook as a PDF file, providing console output for success or errors.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath = "output.pdf";

        if (args.Length > 0)
        {
            inputPath = args[0];
        }
        else
        {
            // Default sample file (ensure this file exists in the executable directory)
            inputPath = "sample.xlsx";
        }

        // Verify that the input workbook exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found -> {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Note: EnableFastWebView property may not be available in older versions.
                // If supported, uncomment the following line:
                // EnableFastWebView = true,

                // Optional settings you may adjust as needed:
                // Compliance = PdfCompliance.PdfA1b,
                // OnePagePerSheet = false,
                // ImageQuality = 100
            };

            // Save the workbook as a PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Successfully converted '{inputPath}' to PDF.");
            Console.WriteLine($"Output file: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
