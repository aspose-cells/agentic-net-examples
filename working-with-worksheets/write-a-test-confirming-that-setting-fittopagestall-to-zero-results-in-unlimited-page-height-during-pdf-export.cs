using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace FitToPagesTallTest
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string pdfPath = Path.Combine(Path.GetTempPath(), "FitToPagesTallTest.pdf");

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook with enough rows to span multiple pages
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate 200 rows with sample data
                for (int row = 0; row < 200; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Row {row + 1}");
                    sheet.Cells[row, 1].PutValue(row * 10);
                }

                // -------------------------------------------------
                // 2. Configure PageSetup:
                //    - Fit to 1 page wide (so width is constrained)
                //    - FitToPagesTall = 0 (unlimited height)
                // -------------------------------------------------
                PageSetup pageSetup = sheet.PageSetup;
                pageSetup.FitToPagesWide = 1;   // constrain width
                pageSetup.FitToPagesTall = 0;   // unlimited height
                pageSetup.PaperSize = PaperSizeType.PaperA4; // deterministic paper size

                // -------------------------------------------------
                // 3. Determine how many pages will be generated
                // -------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    SaveFormat = SaveFormat.Pdf,
                    OnePagePerSheet = false
                };
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                int pageCount = sheetRender.PageCount;

                // -------------------------------------------------
                // 4. Save the workbook as PDF
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"PDF generated at: {pdfPath}");
                Console.WriteLine($"Number of pages that would be generated: {pageCount}");

                if (pageCount > 1)
                {
                    Console.WriteLine("TEST PASSED: FitToPagesTall = 0 resulted in unlimited page height (multiple pages).");
                }
                else
                {
                    Console.WriteLine("TEST FAILED: Expected multiple pages, but PDF would contain a single page.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred during the test:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup of the generated PDF
                // if (File.Exists(pdfPath)) File.Delete(pdfPath);
            }
        }
    }
}