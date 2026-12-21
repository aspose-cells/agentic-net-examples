// Title: Convert an Excel workbook to PDF without accessibility tags using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export Excel to PDF without document structure tags | disable accessibility tags when saving PDF from workbook using Aspose.Cells | Aspose.Cells PdfSaveOptions ExportDocumentStructure false example | convert .xlsx to PDF without tags using Aspose.Cells .NET | remove PDF accessibility tags in Excel to PDF conversion C#
// Tags: Aspose.Cells PdfSaveOptions ExportDocumentStructure | Excel workbook PDF conversion without document structure | C# Aspose.Cells PDF export without accessibility tags | Aspose.Cells PDF conversion settings for simplified PDF | disable PDF document structure Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdf
{
    // Loads an Excel workbook, configures PdfSaveOptions with ExportDocumentStructure set to false to omit accessibility tags, and saves the file as a PDF, handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise use default names.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Verify that the input workbook exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Disable document structure (accessibility tags) to produce a simpler PDF.
                    ExportDocumentStructure = false,

                    // Optional: you can set other options here, e.g., one page per sheet.
                    // OnePagePerSheet = true,
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF \"{outputPath}\" with accessibility tags disabled.");
            }
            catch (Exception ex)
            {
                // Output detailed error information.
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
