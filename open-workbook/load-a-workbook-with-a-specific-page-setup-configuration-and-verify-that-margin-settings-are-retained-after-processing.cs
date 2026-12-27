using System;
using System.IO;
using Aspose.Cells;

namespace PageSetupMarginVerification
{
    class Program
    {
        // Expected margin values (in inches)
        private const double ExpectedLeftMargin   = 0.5;
        private const double ExpectedRightMargin  = 0.5;
        private const double ExpectedTopMargin    = 0.75;
        private const double ExpectedBottomMargin = 0.75;
        // Tolerance for double comparison
        private const double Tolerance = 0.0001;

        static void Main(string[] args)
        {
            string tempFilePath = Path.Combine(Path.GetTempPath(), "MarginDemo.xlsx");

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and configure page margins
                // -------------------------------------------------
                Workbook wbCreate = new Workbook();
                Worksheet wsCreate = wbCreate.Worksheets[0];

                // Set custom margins
                wsCreate.PageSetup.LeftMargin   = ExpectedLeftMargin;
                wsCreate.PageSetup.RightMargin  = ExpectedRightMargin;
                wsCreate.PageSetup.TopMargin    = ExpectedTopMargin;
                wsCreate.PageSetup.BottomMargin = ExpectedBottomMargin;

                // Save the workbook to a temporary file
                wbCreate.Save(tempFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with custom margins saved to: {tempFilePath}");

                // -------------------------------------------------
                // 2. Load the saved workbook and verify margins
                // -------------------------------------------------
                Workbook wbLoad = new Workbook(tempFilePath);
                Worksheet wsLoad = wbLoad.Worksheets[0];
                PageSetup ps = wsLoad.PageSetup;

                bool leftOk   = Math.Abs(ps.LeftMargin   - ExpectedLeftMargin)   < Tolerance;
                bool rightOk  = Math.Abs(ps.RightMargin  - ExpectedRightMargin)  < Tolerance;
                bool topOk    = Math.Abs(ps.TopMargin    - ExpectedTopMargin)    < Tolerance;
                bool bottomOk = Math.Abs(ps.BottomMargin - ExpectedBottomMargin) < Tolerance;

                Console.WriteLine("\nMargin verification results:");
                Console.WriteLine($"Left Margin   : {(leftOk ? "PASS" : "FAIL")} (Actual: {ps.LeftMargin})");
                Console.WriteLine($"Right Margin  : {(rightOk ? "PASS" : "FAIL")} (Actual: {ps.RightMargin})");
                Console.WriteLine($"Top Margin    : {(topOk ? "PASS" : "FAIL")} (Actual: {ps.TopMargin})");
                Console.WriteLine($"Bottom Margin : {(bottomOk ? "PASS" : "FAIL")} (Actual: {ps.BottomMargin})");

                if (leftOk && rightOk && topOk && bottomOk)
                {
                    Console.WriteLine("\nAll margin settings are retained after processing.");
                }
                else
                {
                    Console.WriteLine("\nOne or more margin settings were not retained.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the temporary file if you wish
                // File.Delete(tempFilePath);
            }
        }
    }
}