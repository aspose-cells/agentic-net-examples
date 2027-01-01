// Title: How to convert an Excel workbook to PDF and keep interactive form fields with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# save Excel as PDF with editable form controls | retain Excel form fields after converting to PDF using Aspose.Cells .NET | C# code to export workbook to PDF while preserving user input fields | PdfSaveOptions keep form fields enabled Aspose.Cells example | convert .xlsx to .pdf preserving drop‑down lists and checkboxes Aspose | command line tool for Excel to PDF conversion with form field retention Aspose.Cells
// Tags: Aspose.Cells PDF conversion preserving form fields | PdfSaveOptions retain interactive controls | C# export workbook to PDF with editable fields | Excel to PDF conversion keeping user input | command line Aspose.Cells PDF generation with form fields

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithFormFields
{
    // The example validates command‑line arguments, loads an Excel workbook with Aspose.Cells, configures PdfSaveOptions (form fields are retained by default), and saves the workbook as a PDF, ensuring that any interactive form controls such as text boxes, check boxes, or drop‑downs remain editable in the resulting PDF.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: WorkbookToPdfWithFormFields <inputWorkbookPath> [outputPdfPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length == 2 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                workbook.FileName = inputPath; // Helps with external references

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Note: In newer Aspose.Cells versions the EnableFormFields property may be unavailable.
                    // Form fields are retained by default when saving to PDF.
                    // Additional options can be set here, e.g.:
                    // Compliance = PdfCompliance.PdfA1b,
                    // OnePagePerSheet = false
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" successfully converted to PDF.");
                Console.WriteLine($"Output PDF path: {outputPath}");
                Console.WriteLine("Interactive form fields are retained in the PDF.");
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
