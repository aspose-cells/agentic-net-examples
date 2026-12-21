// Title: C# unit test using Aspose.Cells to validate SUMPRODUCT formula calculation
// Common Searches: how to write a unit test for SUMPRODUCT formula with Aspose.Cells in C# | Aspose.Cells calculate SUMPRODUCT and verify result in a unit test | C# example of testing Excel SUMPRODUCT using the Aspose.Cells library | unit testing array formulas in Aspose.Cells .NET | validate Excel SUMPRODUCT calculation with Aspose.Cells in automated tests
// Tags: Aspose.Cells SUMPRODUCT unit test | C# Excel formula validation with Aspose.Cells | array formula calculation verification .NET | assert SUMPRODUCT result tolerance Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsSumProductTest
{
    // The example creates a Workbook, populates two column ranges with numeric values, applies the SUMPRODUCT(A1:A3,B1:B3) formula to a cell, triggers calculation, and asserts that the result equals 66.0 within a 1e-9 tolerance, throwing an exception on mismatch.
    class Program
    {
        static int Main(string[] args)
        {
            try
            {
                TestSumProduct();
                Console.WriteLine("All tests passed.");
                return 0; // success
            }
            catch (Exception ex)
            {
                Console.WriteLine("Test failed: " + ex.Message);
                return 1; // failure
            }
        }

        private static void TestSumProduct()
        {
            // Arrange: create workbook and fill data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // First array: {2, 3, 5}
            sheet.Cells["A1"].PutValue(2);
            sheet.Cells["A2"].PutValue(3);
            sheet.Cells["A3"].PutValue(5);

            // Second array: {4, 6, 8}
            sheet.Cells["B1"].PutValue(4);
            sheet.Cells["B2"].PutValue(6);
            sheet.Cells["B3"].PutValue(8);

            // Expected SUMPRODUCT = 2*4 + 3*6 + 5*8 = 8 + 18 + 40 = 66
            double expected = 66.0;

            // Act: place formula and calculate
            sheet.Cells["C1"].Formula = "SUMPRODUCT(A1:A3,B1:B3)";
            workbook.CalculateFormula();

            // Retrieve the calculated value
            object resultObj = sheet.Cells["C1"].Value;
            if (resultObj == null)
                throw new InvalidOperationException("Formula result is null.");

            double actual;
            try
            {
                actual = Convert.ToDouble(resultObj);
            }
            catch (Exception convEx)
            {
                throw new InvalidOperationException($"Unable to convert formula result to double: {convEx.Message}");
            }

            // Assert: compare with tolerance to avoid floating‑point issues
            const double tolerance = 1e-9;
            if (Math.Abs(actual - expected) > tolerance)
            {
                throw new InvalidOperationException(
                    $"SUMPRODUCT returned {actual}, but expected {expected}.");
            }

            // Optional: demonstrate that the workbook can be saved (not required for the test)
            // workbook.Save("SumProductDemo.xlsx");
        }
    }
}
