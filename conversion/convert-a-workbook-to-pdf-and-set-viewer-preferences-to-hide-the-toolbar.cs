// Title: Convert an Excel workbook to PDF with Aspose.Cells for .NET and understand the lack of viewer‑preference support for hiding the toolbar
// Common Searches: Aspose.Cells C# convert Excel file to PDF without toolbar | how to hide PDF toolbar when saving workbook using Aspose.Cells .NET | PdfSaveOptions viewer preferences not supported Aspose.Cells | C# export Excel to PDF and set viewer preferences Aspose.Cells | Aspose.Cells PDF export hide toolbar limitation
// Tags: Aspose.Cells PDF conversion with PdfSaveOptions | Excel workbook to PDF export C# Aspose.Cells | viewer preferences limitation in Aspose.Cells PDF export | C# Aspose.Cells PDFSaveOptions usage | export Excel to PDF without toolbar using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    // The example loads an Excel workbook, creates a PdfSaveOptions object, notes that viewer preferences such as HideToolbar are not supported in the current Aspose.Cells version, and then saves the workbook as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfExport <inputWorkbookPath> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input workbook file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // NOTE: ViewerPreferences (e.g., HideToolbar) are not available in the current Aspose.Cells version.
                // The workbook will be saved as PDF without additional viewer preferences.

                // Save the workbook as PDF with the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
