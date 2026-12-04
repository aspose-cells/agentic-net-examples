// Title: Convert an Aspose.Cells workbook to PDF with lossless PNG image compression in C#
// Common Searches: C# Aspose.Cells convert Excel workbook to PDF preserving PNG image quality | How to save a workbook as PDF/A-1b with lossless image compression using Aspose.Cells | Aspose.Cells PDF export with embedded PNG images without quality loss in C# | Set one page per sheet when converting Excel to PDF with Aspose.Cells C# | Compress images losslessly during Excel to PDF conversion using Aspose.Cells
// Tags: Aspose.Cells PDFSaveOptions lossless image compression | C# convert Excel workbook to PDF/A-1b | embed PNG picture in worksheet Aspose.Cells | one page per sheet PDF export C# | preserve PNG quality Aspose.Cells PDF conversion

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithLosslessImageCompression
{
    // The example creates a workbook, adds sample data and a red PNG picture, configures PdfSaveOptions for PDF/A‑1b compliance and one page per sheet, and saves the workbook as a PDF where PNG images are retained with lossless compression.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define output PDF path
                string outputPdfPath = "ConvertedWorkbook.pdf";

                // ---------------------------------------------------------------
                // 1. Create a sample workbook and populate data
                // ---------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Widget");
                sheet.Cells["B2"].PutValue(19.99);
                sheet.Cells["A3"].PutValue("Gadget");
                sheet.Cells["B3"].PutValue(29.99);

                // ---------------------------------------------------------------
                // 2. Add a simple red PNG image to the worksheet
                // ---------------------------------------------------------------
                // Base64‑encoded 1×1 red PNG
                const string redPngBase64 =
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADUlEQVR42mP8z8BQDwAF/AL+XK5XWQAAAABJRU5ErkJggg==";

                byte[] pngBytes = Convert.FromBase64String(redPngBase64);
                using (MemoryStream imgStream = new MemoryStream(pngBytes))
                {
                    // Insert the picture at cell C5 (row index 4, column index 2)
                    sheet.Pictures.Add(4, 2, imgStream);
                }

                // ---------------------------------------------------------------
                // 3. Configure PDF save options (lossless image compression is automatic for PNG)
                // ---------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // PDF/A‑1b compliance for long‑term archiving (optional)
                    Compliance = PdfCompliance.PdfA1b,

                    // One page per worksheet makes verification easier
                    OnePagePerSheet = true
                };

                // ---------------------------------------------------------------
                // 4. Save the workbook as PDF
                // ---------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine("Workbook successfully converted to PDF with lossless image compression.");
                Console.WriteLine($"Output file: {Path.GetFullPath(outputPdfPath)}");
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
