// Title: Convert an Excel workbook to PDF with Aspose.Cells for .NET (annotation flattening considerations)
// Common Searches: Aspose.Cells C# save workbook as PDF including cell comments in page content | How to flatten Excel annotations when exporting to PDF using Aspose.Cells .NET | PdfSaveOptions property to merge annotations into PDF output in Aspose.Cells | C# convert XLSX to PDF with comments merged using Aspose.Cells | Which Aspose.Cells version supports FlattenAllAnnotations for PDF export
// Tags: Aspose.Cells PDF export with PdfSaveOptions | merge cell comments into PDF using Aspose.Cells | Workbook.Save PDF conversion C# | annotation handling in Aspose.Cells PDF output | Excel to PDF conversion preserving comments Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfFlattenAnnotations
{
    // The example loads an Excel workbook, configures PdfSaveOptions (noting that the FlattenAllAnnotations property is only available in newer Aspose.Cells releases), and saves the workbook as a PDF file using Workbook.Save. It includes command‑line argument validation and basic error handling for missing files and conversion failures.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookToPdfFlattenAnnotations <inputWorkbookPath> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook (supports XLS, XLSX, CSV, etc.)
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Note: The FlattenAllAnnotations property is not available in this version of Aspose.Cells.
                    // If flattening is required, ensure you are using a version that supports it.
                    // OnePagePerSheet = true,
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
