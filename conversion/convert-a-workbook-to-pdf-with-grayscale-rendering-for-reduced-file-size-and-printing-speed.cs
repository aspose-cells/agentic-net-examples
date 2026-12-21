// Title: How to convert an Excel .xlsx file to PDF with one page per sheet using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# export Excel workbook to PDF one page per sheet | C# save .xlsx as PDF with each worksheet on a separate page using Aspose | PdfSaveOptions OnePagePerSheet example in Aspose.Cells .NET | Convert Excel to PDF programmatically with Aspose.Cells and reduce file size | Aspose.Cells command line convert workbook to PDF with single page per sheet
// Tags: Aspose.Cells PdfSaveOptions OnePagePerSheet | C# Excel to PDF conversion Aspose.Cells | single page per sheet PDF export | reduce PDF file size Aspose.Cells conversion | programmatic workbook to PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfGrayscale
{
    // The sample loads an Excel workbook, configures PdfSaveOptions to place each worksheet on its own PDF page, and saves the result as a PDF file using Aspose.Cells for .NET, handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = Path.ChangeExtension(inputPath, ".pdf");

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per sheet can improve printing speed
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("Workbook successfully converted to PDF:");
                Console.WriteLine($"  Input : {Path.GetFullPath(inputPath)}");
                Console.WriteLine($"  Output: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
