// Title: How to render solid gridlines when converting an XLSX workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert Excel to PDF with solid gridlines | Set GridlineType to Hair in PdfSaveOptions for PDF export | Render visible gridlines in PDF generated from XLSX using Aspose.Cells | C# Aspose.Cells PDF export one page per sheet with gridlines enabled | Enable thin solid‑like gridlines in PDF output from Aspose.Cells | PdfSaveOptions GridlineType options example for PDF conversion
// Tags: PdfSaveOptions GridlineType Hair | Aspose.Cells PDF export with gridlines | C# Excel to PDF solid gridlines | OnePagePerSheet option Aspose.Cells | render hair‑style gridlines PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SolidGridlinesPdfDemo
{
    // The example loads an XLSX workbook, configures PdfSaveOptions to use GridlineType.Hair (a thin solid‑like line) and OnePagePerSheet = true, then saves the workbook as a PDF, providing error handling for missing files and conversion failures.
    class Program
    {
        static void Main(string[] args)
        {
            // Input XLSX file – you can change the path as needed
            string inputPath = "input.xlsx";
            // Output PDF file
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook from the XLSX file
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options (inherits from ImageOrPrintOptions)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render gridlines – the closest to solid is Hair (thin line)
                    GridlineType = GridlineType.Hair,

                    // Optional: put each worksheet on a separate PDF page
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully created with solid-like gridlines: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
