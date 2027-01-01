using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsFitToPagesWideTest
{
    /// <summary>
    /// Contains methods that verify the FitToPagesWide property limits the number of printed pages.
    /// </summary>
    public class FitToPagesWideTests
    {
        private const int TotalColumns = 10; // A-J

        /// <summary>
        /// Creates a workbook with a single row of data across several columns and sets a print area.
        /// </summary>
        private Workbook CreateWorkbookWithData()
        {
            var workbook = new Workbook();
            var sheet = workbook.Worksheets[0];

            // Populate a single row with data across many columns
            for (int col = 0; col < TotalColumns; col++)
            {
                sheet.Cells[0, col].PutValue($"Col{col + 1}");
                // Increase column width to ensure the data spans multiple printed pages
                sheet.Cells.SetColumnWidth(col, 30);
            }

            // Define the print area to include all populated cells
            // Use CellsHelper to get the address of the last column in row 1 (zero‑based index)
            string endCell = CellsHelper.CellIndexToName(0, TotalColumns - 1); // e.g., "J1"
            sheet.PageSetup.PrintArea = $"A1:{endCell}";

            // Ensure rows fit on a single page vertically
            sheet.PageSetup.FitToPagesTall = 1;

            return workbook;
        }

        /// <summary>
        /// Returns the number of printed pages based on the current page setup.
        /// </summary>
        private int GetPrintedPageCount(Workbook workbook)
        {
            var sheet = workbook.Worksheets[0];
            var options = new ImageOrPrintOptions(); // default options
            CellArea[] pageBreaks = sheet.GetPrintingPageBreaks(options);
            return pageBreaks?.Length ?? 0;
        }

        /// <summary>
        /// Simple assertion helper that throws an exception when the condition is false.
        /// </summary>
        private void AssertEqual(int expected, int actual, string message)
        {
            if (expected != actual)
                throw new Exception($"Assertion failed: {message} Expected={expected}, Actual={actual}");
        }

        public void FitToPagesWide_OnePage_ShouldResultInSinglePrintedPage()
        {
            var wb = CreateWorkbookWithData();
            var sheet = wb.Worksheets[0];
            sheet.PageSetup.FitToPagesWide = 1; // force all columns onto one page

            int pageCount = GetPrintedPageCount(wb);
            AssertEqual(1, pageCount, "FitToPagesWide = 1 should produce exactly one printed page.");
        }

        public void FitToPagesWide_TwoPages_ShouldResultInTwoPrintedPages()
        {
            var wb = CreateWorkbookWithData();
            var sheet = wb.Worksheets[0];
            sheet.PageSetup.FitToPagesWide = 2; // split columns across two pages

            int pageCount = GetPrintedPageCount(wb);
            AssertEqual(2, pageCount, "FitToPagesWide = 2 should produce exactly two printed pages.");
        }

        public void FitToPagesWide_ThreePages_ShouldResultInThreePrintedPages()
        {
            var wb = CreateWorkbookWithData();
            var sheet = wb.Worksheets[0];
            sheet.PageSetup.FitToPagesWide = 3; // split columns across three pages

            int pageCount = GetPrintedPageCount(wb);
            AssertEqual(3, pageCount, "FitToPagesWide = 3 should produce exactly three printed pages.");
        }

        /// <summary>
        /// Executes all test methods and reports the result.
        /// </summary>
        public void RunAll()
        {
            try
            {
                FitToPagesWide_OnePage_ShouldResultInSinglePrintedPage();
                Console.WriteLine("FitToPagesWide_OnePage test passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"FitToPagesWide_OnePage test failed: {ex.Message}");
                throw;
            }

            try
            {
                FitToPagesWide_TwoPages_ShouldResultInTwoPrintedPages();
                Console.WriteLine("FitToPagesWide_TwoPages test passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"FitToPagesWide_TwoPages test failed: {ex.Message}");
                throw;
            }

            try
            {
                FitToPagesWide_ThreePages_ShouldResultInThreePrintedPages();
                Console.WriteLine("FitToPagesWide_ThreePages test passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"FitToPagesWide_ThreePages test failed: {ex.Message}");
                throw;
            }
        }
    }

    class Program
    {
        static int Main(string[] args)
        {
            try
            {
                var tests = new FitToPagesWideTests();
                tests.RunAll();
                Console.WriteLine("All tests completed successfully.");
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test execution terminated with error: {ex.Message}");
                return 1;
            }
        }
    }
}