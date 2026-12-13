// Title: Set workbook and worksheet paper size to Letter and export to PDF with pagination using Aspose.Cells for .NET
// Common Searches: how to set workbook default paper size to Letter in Aspose.Cells C# before saving as PDF | Aspose.Cells C# export Excel to PDF with Letter page size and preserve multiple pages per sheet | verify PDF page count after converting an Excel workbook to PDF with Aspose.Cells in .NET | set each worksheet PageSetup PaperSize to Letter using Aspose.Cells API | configure PdfSaveOptions for PDF/A-1b compliance in Aspose.Cells C#
// Tags: Aspose.Cells workbook default paper size Letter | Aspose.Cells worksheet PageSetup PaperSize Letter | Aspose.Cells export to PDF with custom paper size | Aspose.Cells PdfSaveOptions PDF/A-1b compliance | Aspose.Cells pagination OnePagePerSheet false | Aspose.Cells verify PDF file creation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfPageCountDemo
{
    // The example loads an Excel workbook with Aspose.Cells, sets the workbook's default paper size and each worksheet's PageSetup to Letter, configures PdfSaveOptions (including OnePagePerSheet = false and PDF/A‑1b compliance), saves the workbook as a PDF, and confirms that the PDF file was generated, handling any exceptions that occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputWorkbookPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // Validate input file existence
            if (!File.Exists(inputWorkbookPath))
            {
                Console.Error.WriteLine($"Error: Input workbook \"{inputWorkbookPath}\" does not exist.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine($"Workbook \"{inputWorkbookPath}\" loaded successfully.");

                // ------------------------------------------------------------
                // 2. Apply printer paper size "Letter"
                // ------------------------------------------------------------
                // Set the default paper size for the whole workbook
                workbook.Settings.PaperSize = PaperSizeType.PaperLetter;
                Console.WriteLine("WorkbookSettings.PaperSize set to Letter.");

                // Ensure each worksheet uses the same paper size
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.PageSetup.PaperSize = PaperSizeType.PaperLetter;
                }
                Console.WriteLine("All worksheets PageSetup.PaperSize set to Letter.");

                // ------------------------------------------------------------
                // 3. Save the workbook as PDF
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep natural pagination based on print area
                    OnePagePerSheet = false,
                    // Example compliance setting (optional)
                    Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF to \"{outputPdfPath}\".");

                // ------------------------------------------------------------
                // 4. Verify that the PDF file was created
                // ------------------------------------------------------------
                if (File.Exists(outputPdfPath))
                {
                    Console.WriteLine("PDF file creation verified.");
                }
                else
                {
                    Console.Error.WriteLine("Error: PDF file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.Error.WriteLine("An exception occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
