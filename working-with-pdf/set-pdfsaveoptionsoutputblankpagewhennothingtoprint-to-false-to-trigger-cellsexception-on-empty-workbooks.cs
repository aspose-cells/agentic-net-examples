using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfBlankPageDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the output PDF files
            const string outputWithBlankPage = "EmptyWorkbook_WithBlankPage.pdf";
            const string outputWithoutBlankPage = "EmptyWorkbook_WithoutBlankPage.pdf";

            // Create a new empty workbook (contains one empty worksheet)
            Workbook emptyWorkbook = new Workbook();

            // ------------------------------------------------------------
            // Scenario 1: OutputBlankPageWhenNothingToPrint = true
            // This should generate a PDF with a single blank page and NOT throw.
            // ------------------------------------------------------------
            try
            {
                PdfSaveOptions optionsWithBlank = new PdfSaveOptions
                {
                    OutputBlankPageWhenNothingToPrint = true,
                    OnePagePerSheet = true // ensure one page per sheet for clarity
                };

                emptyWorkbook.Save(outputWithBlankPage, optionsWithBlank);
                Console.WriteLine($"PDF saved successfully with a blank page: {outputWithBlankPage}");
            }
            catch (CellsException ex)
            {
                Console.WriteLine("Unexpected CellsException when OutputBlankPageWhenNothingToPrint = true:");
                Console.WriteLine($"Message: {ex.Message}");
                // CellsException may not expose an ErrorCode property in newer versions
                Console.WriteLine($"Source: {ex.Source}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected exception in Scenario 1:");
                Console.WriteLine(ex);
            }

            // ------------------------------------------------------------
            // Scenario 2: OutputBlankPageWhenNothingToPrint = false
            // This should trigger a CellsException because there is nothing to print.
            // ------------------------------------------------------------
            try
            {
                PdfSaveOptions optionsWithoutBlank = new PdfSaveOptions
                {
                    OutputBlankPageWhenNothingToPrint = false,
                    OnePagePerSheet = true
                };

                // Attempt to save – expected to fail
                emptyWorkbook.Save(outputWithoutBlankPage, optionsWithoutBlank);
                Console.WriteLine($"PDF saved (unexpected) without a blank page: {outputWithoutBlankPage}");
            }
            catch (CellsException ex)
            {
                // Expected path – display detailed information
                Console.WriteLine("Expected CellsException caught:");
                Console.WriteLine($"Message   : {ex.Message}");
                Console.WriteLine($"Source    : {ex.Source}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
            catch (Exception ex)
            {
                // Any other unexpected exception
                Console.WriteLine("Unexpected exception in Scenario 2:");
                Console.WriteLine(ex);
            }

            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}