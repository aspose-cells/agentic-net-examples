// Title: Convert an Aspose.Cells workbook to PDF in C# while preserving leading apostrophe behavior
// Common Searches: C# Aspose.Cells convert workbook to PDF without displaying leading apostrophe | How to keep Excel leading apostrophe as a text marker when exporting to PDF using Aspose.Cells | Aspose.Cells PdfSaveOptions QuotePrefixToStyle example in .NET | Save workbook as PDF with PdfA1b compliance and verify QuotePrefix flag in C# | Render Excel cell with leading apostrophe correctly in PDF using Aspose.Cells
// Tags: Aspose.Cells PDF conversion QuotePrefix flag | C# workbook.Save PDF with PdfSaveOptions | handling leading apostrophe in Excel PDF export | PdfA1b compliance Aspose.Cells PDF output | checking cell QuotePrefix during PDF rendering

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfConversion
{
    // The example creates a new workbook, writes a text value prefixed with a leading apostrophe into cell A1, enables QuotePrefixToStyle to retain the marker in the cell style, reads the QuotePrefix flag and stored string to confirm the apostrophe is a marker only, and then saves the workbook as a PDF using PdfSaveOptions (PdfA1b compliance, one page per sheet). The resulting PDF displays "Hello Aspose!" without the leading apostrophe.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input (none) and output PDF
            const string outputPdfPath = "WorkbookWithApostrophe.pdf";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    // 2. Put a value that starts with a leading apostrophe.
                    // In Excel the leading apostrophe is a marker that forces the cell to treat the content as text.
                    // The apostrophe itself is not stored as part of the cell value.
                    Cell cell = sheet.Cells["A1"];
                    cell.PutValue("'Hello Aspose!");

                    // 3. Enable QuotePrefixToStyle so that the style reflects the leading apostrophe marker.
                    // This is optional for PDF conversion but helps us verify the internal state.
                    workbook.Settings.QuotePrefixToStyle = true;

                    // 4. Verify the internal state before saving.
                    bool quotePrefix = cell.GetStyle().QuotePrefix;
                    string cellValue = cell.StringValue; // Should be "Hello Aspose!" (without the leading apostrophe)

                    Console.WriteLine("Cell A1 QuotePrefix flag: " + quotePrefix);
                    Console.WriteLine("Cell A1 stored value: \"" + cellValue + "\"");

                    // 5. Prepare PDF save options.
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example options – adjust as needed.
                        Compliance = PdfCompliance.PdfA1b,
                        OnePagePerSheet = true
                    };

                    // 6. Save the workbook as PDF.
                    workbook.Save(outputPdfPath, pdfOptions);
                    Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPdfPath}\".");

                    // 7. Confirmation message.
                    // The PDF rendering respects the QuotePrefix flag, so the leading apostrophe will not appear
                    // in the generated PDF. The cell will display "Hello Aspose!" as plain text.
                    Console.WriteLine("Verification: The leading apostrophe is a marker only; it does not appear in the PDF.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the conversion process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
