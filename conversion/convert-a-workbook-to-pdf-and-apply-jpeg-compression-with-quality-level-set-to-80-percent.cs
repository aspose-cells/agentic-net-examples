// Title: Convert an Excel workbook to PDF with 80% JPEG image quality using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert XLSX to PDF with specific JPEG compression level | How to set JPEG quality to 80% when saving PDF from Excel using Aspose.Cells | C# PdfSaveOptions image resample 96 DPI 80% quality Aspose.Cells example | Save workbook as PDF with reduced image size using Aspose.Cells .NET | Adjust image compression in PDF output from Excel with Aspose.Cells
// Tags: Aspose.Cells PDFSaveOptions image resample | Excel to PDF conversion JPEG quality control | C# set PDF image compression Aspose.Cells | Workbook save as PDF 80% JPEG quality | Aspose.Cells image resampling 96 DPI

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel file (input.xlsx) into an Aspose.Cells Workbook, configures PdfSaveOptions to resample images at 96 PPI with JPEG quality set to 80%, and saves the result as a PDF (output.pdf). It includes file existence checking and exception handling for robust conversion.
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
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputPath);

            // Create PDF save options and set JPEG compression quality to 80%
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Set image resampling with desired PPI (e.g., 96) and JPEG quality (80)
            pdfOptions.SetImageResample(96, 80);

            // Save the workbook as a PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Successfully converted \"{inputPath}\" to PDF with JPEG quality 80%.");
            Console.WriteLine($"Output file: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
