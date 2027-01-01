using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfPageCountValidator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary workbook and the resulting PDF
            const string workbookPath = "sample.xlsx";
            const string pdfPath = "sample.pdf";

            // Define the maximum number of pages allowed in the PDF
            const int maxPages = 5;

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with enough data to generate many pages
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate the sheet with data that will span multiple printed pages
                for (int row = 0; row < 200; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Optional: set print area to the whole used range
                sheet.PageSetup.PrintArea = "A1:J200";

                // Save the workbook to a file (optional, just for reference)
                workbook.Save(workbookPath, SaveFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Determine the number of pages that will be generated
                // -----------------------------------------------------------------
                int actualPageCount;
                try
                {
                    // Use WorkbookRender to obtain the page count without saving the PDF
                    ImageOrPrintOptions renderOptions = new ImageOrPrintOptions();
                    WorkbookRender renderer = new WorkbookRender(workbook, renderOptions);
                    actualPageCount = renderer.PageCount;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to retrieve page count: {ex.Message}");
                    throw;
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook as PDF
                // -----------------------------------------------------------------
                try
                {
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // One page per sheet disabled to allow pagination
                        OnePagePerSheet = false
                    };

                    workbook.Save(pdfPath, pdfOptions);
                    Console.WriteLine($"Workbook saved to PDF at '{pdfPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save PDF: {ex.Message}");
                    throw;
                }

                // -----------------------------------------------------------------
                // 4. Validate the page count against the MaxPages limit
                // -----------------------------------------------------------------
                Console.WriteLine($"Estimated PDF page count: {actualPageCount}");
                if (actualPageCount <= maxPages)
                {
                    Console.WriteLine("SUCCESS: PDF page count respects the MaxPages limit.");
                }
                else
                {
                    Console.WriteLine($"FAILURE: PDF contains {actualPageCount} pages, which exceeds the MaxPages limit of {maxPages}.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary files if desired
                // Uncomment the following lines to delete the intermediate files
                // if (File.Exists(workbookPath)) File.Delete(workbookPath);
                // if (File.Exists(pdfPath)) File.Delete(pdfPath);
            }
        }
    }
}