// Title: Fit all worksheet columns onto a single PDF page when converting Excel to PDF with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert Excel to PDF with columns scaled to one page | How to use OnePagePerSheet in PdfSaveOptions for PDF export in Aspose.Cells | C# code to fit entire worksheet width on a single PDF page using Aspose.Cells | Save Excel workbook as a single‑page PDF per sheet with Aspose.Cells .NET | Aspose.Cells PDFSaveOptions example for fitting columns to one page C#
// Tags: Aspose.Cells PdfSaveOptions OnePagePerSheet | Excel to PDF single-page conversion C# | fit worksheet columns to one PDF page | C# workbook.Save PDF column scaling | Aspose.Cells column width scaling PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfConversion
{
    // The example loads an Excel workbook, calculates formulas, sets PdfSaveOptions.OnePagePerSheet to true so each worksheet fits on a single PDF page, and saves the result as a PDF using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Calculate all formulas before saving
                workbook.CalculateFormula();

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each worksheet is rendered on a single page
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF with the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully saved PDF to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
