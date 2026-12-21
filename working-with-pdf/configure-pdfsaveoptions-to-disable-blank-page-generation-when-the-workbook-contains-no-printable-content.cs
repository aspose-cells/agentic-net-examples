// Title: How to suppress blank page creation when exporting an empty Excel workbook to PDF with Aspose.Cells for .NET
// Common Searches: Aspose.Cells export empty workbook to PDF without generating a blank page | C# PdfSaveOptions OutputBlankPageWhenNothingToPrint false example | prevent blank page in PDF conversion using Aspose.Cells .NET | verify zero pages after saving empty workbook as PDF with Aspose.Cells | disable blank page generation in Aspose.Cells PDF export settings
// Tags: PdfSaveOptions OutputBlankPageWhenNothingToPrint | Aspose.Cells suppress blank PDF page | C# SheetRender page count zero | OnePagePerSheet option Aspose.Cells | empty workbook PDF conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType enum

// The sample creates an empty Workbook, sets PdfSaveOptions.OutputBlankPageWhenNothingToPrint to false and OnePagePerSheet to true, saves the workbook as a PDF, and uses SheetRender with matching ImageOrPrintOptions to confirm that no pages are generated.
class Program
{
    static void Main()
    {
        // Path for the output PDF
        string outputPdfPath = "EmptyWorkbook.pdf";

        try
        {
            // 1. Create a new empty workbook
            Workbook workbook = new Workbook();

            // 2. Ensure the first worksheet has no printable content (leave it empty)

            // 3. Configure PdfSaveOptions to suppress blank pages
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OutputBlankPageWhenNothingToPrint = false, // Do not generate a blank page
                OnePagePerSheet = true                     // Keep each sheet on a single page
            };

            // 4. Save the workbook as PDF using the configured options
            workbook.Save(outputPdfPath, pdfOptions);
            Console.WriteLine($"Workbook saved to PDF: {outputPdfPath}");

            // 5. Verify that no pages were generated using SheetRender
            ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,                 // Required property
                OutputBlankPageWhenNothingToPrint = false,
                OnePagePerSheet = true
            };

            SheetRender renderer = new SheetRender(workbook.Worksheets[0], renderOptions);
            Console.WriteLine($"Page count reported by SheetRender: {renderer.PageCount}");

            if (renderer.PageCount == 0)
                Console.WriteLine("Success: No blank page was generated for the empty workbook.");
            else
                Console.WriteLine("Warning: A blank page was generated despite the setting.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
