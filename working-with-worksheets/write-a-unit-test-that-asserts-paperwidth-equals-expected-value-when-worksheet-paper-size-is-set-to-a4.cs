using System;
using Aspose.Cells;

namespace AsposeCellsPaperSizeTest
{
    class Program
    {
        // Simple assertion helper – throws an exception when the condition is false
        static void AssertEqual(double actual, double expected, double tolerance, string message)
        {
            if (Math.Abs(actual - expected) > tolerance)
            {
                throw new Exception($"{message} Expected: {expected}, Actual: {actual}, Tolerance: {tolerance}");
            }
        }

        // Unit‑style test that verifies the PaperWidth for an A4 page setup
        static void TestPaperWidthA4()
        {
            try
            {
                // 1. Create a new workbook (contains one default worksheet)
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // 3. Set the paper size to A4
                sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;

                // 4. Retrieve the calculated PaperWidth (in inches – 1 inch = 72 points)
                double paperWidthInches = sheet.PageSetup.PaperWidth;

                // 5. Expected width for A4:
                //    A4 width = 210 mm = 8.2677165354 inches
                const double inchesPerMillimeter = 0.0393700787;
                double expectedWidthInches = 210.0 * inchesPerMillimeter; // ≈ 8.2677 in

                // 6. Allow a small tolerance because of floating‑point rounding
                const double tolerance = 0.01; // 0.01 inch tolerance

                // 7. Perform the assertion
                AssertEqual(paperWidthInches, expectedWidthInches, tolerance,
                    "PaperWidth does not match the expected A4 width.");

                // 8. If we reach this line, the test passed
                Console.WriteLine($"Test passed – PaperWidth = {paperWidthInches:F4} inches (expected ≈ {expectedWidthInches:F4} inches).");
            }
            catch (Exception ex)
            {
                // Re‑throw to be handled by the caller
                throw new Exception("TestPaperWidthA4 failed: " + ex.Message, ex);
            }
        }

        static void Main(string[] args)
        {
            try
            {
                TestPaperWidthA4();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Test failed: " + ex.Message);
                Environment.ExitCode = 1;
            }
        }
    }
}