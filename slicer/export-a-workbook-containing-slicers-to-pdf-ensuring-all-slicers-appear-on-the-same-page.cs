// Title: Export an Excel workbook containing slicers to a single-page PDF with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook with slicers to PDF on one page | How to keep slicers visible when converting Excel to PDF using Aspose.Cells | PdfSaveOptions OnePagePerSheet slicer rendering example in C# | C# code to save an Excel file that has slicers as a single-page PDF | Export slicer-enabled worksheet to PDF using Aspose.Cells .NET
// Tags: Aspose.Cells PDF export with slicers | OnePagePerSheet PdfSaveOptions | SheetSet.All PDF conversion | C# export Excel slicers to PDF | render slicers in PDF using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Slicers;   // Required for Slicer class

namespace ExportSlicersToPdf
{
    // The sample loads an Excel workbook that includes slicers, sets PdfSaveOptions with OnePagePerSheet=true and SheetSet.All, and saves the workbook as a PDF where all visible slicers are rendered on a single page.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input workbook (must contain slicers) and the output PDF.
            string inputPath = "SlicerWorkbook.xlsx";
            string outputPath = "SlicerWorkbook.pdf";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook that contains slicers.
                Workbook workbook = new Workbook(inputPath);

                // Note: Slicers are rendered automatically when they are visible in the worksheet.
                // If you need to ensure slicers are visible, set their visibility in the source file.

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    SheetSet = SheetSet.All
                };

                // Save the workbook as a PDF with the specified options.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Success: Workbook exported to PDF \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any exception details to aid troubleshooting.
                Console.WriteLine($"Error during PDF export: {ex.GetType().Name} - {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
