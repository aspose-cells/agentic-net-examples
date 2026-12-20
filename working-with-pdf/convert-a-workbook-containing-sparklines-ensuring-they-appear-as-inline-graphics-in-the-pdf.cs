// Title: Convert an Excel workbook with sparklines to PDF as inline graphics using Aspose.Cells for .NET
// Common Searches: how to keep sparklines visible when saving Excel to PDF with Aspose.Cells C# | Aspose.Cells C# export workbook containing sparklines to PDF | render sparklines on a single PDF page using PdfSaveOptions Aspose.Cells | convert Excel file with sparklines to PDF inline graphics in .NET | preserve sparkline formatting during Excel to PDF conversion using Aspose.Cells
// Tags: Aspose.Cells PDF conversion with sparklines | C# PdfSaveOptions OnePagePerSheet | inline sparkline rendering in PDF | Excel to PDF export preserving sparklines | Aspose.Cells workbook to PDF inline graphics

using System;
using System.IO;
using Aspose.Cells;

namespace SparklinePdfExport
{
    // The sample loads an Excel workbook that contains sparklines, sets PdfSaveOptions with OnePagePerSheet enabled, and saves the workbook as a PDF, ensuring the sparklines are rendered as inline graphics in the output document.
    class Program
    {
        static void Main(string[] args)
        {
            // Resolve input and output file names
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (including sparklines)
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per worksheet for clearer layout
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at \"{outputPath}\".");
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
