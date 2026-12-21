// Title: Write a C# unit test for Aspose.Cells DATE formula to verify Excel serial numbers, month overflow and leap‑year handling
// Common Searches: C# unit test Aspose.Cells DATE formula returns correct OADate serial number | how to test month overflow in Excel DATE function using Aspose.Cells | verify leap year date calculation with Aspose.Cells DATE in .NET unit test | Aspose.Cells calculate formula unit testing for DATE(2023,5,15) serial value | unit testing Excel DATE function with Aspose.Cells workbook in C#
// Tags: Aspose.Cells DATE formula unit test | Excel OADate serial verification C# | month overflow handling Aspose.Cells | leap year date calculation Aspose.Cells | calculate formula workbook Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsDateFunctionUnitTest
{
    // The example defines a static test class that creates a new Workbook, assigns DATE formulas (simple date, month overflow, and leap‑year date) to cells, runs CalculateFormula, and asserts that the resulting double values match the expected .NET OADate serial numbers within a tiny epsilon, throwing detailed exceptions on mismatch.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                DateFunctionTests.RunAllTests();
                Console.WriteLine("All DATE function tests passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("DATE function test failed: " + ex.Message);
                Environment.Exit(1);
            }
        }
    }

    public static class DateFunctionTests
    {
        public static void RunAllTests()
        {
            TestDateFunction_SimpleDate();
            TestDateFunction_MonthOverflow();
            TestDateFunction_LeapYear();
        }

        private static void TestDateFunction_SimpleDate()
        {
            try
            {
                // Arrange
                var workbook = new Workbook(); // default 1900 date system
                Worksheet sheet = workbook.Worksheets[0];
                Cell cell = sheet.Cells["A1"];
                cell.Formula = "DATE(2023,5,15)";

                // Act
                workbook.CalculateFormula();

                // Expected serial number using .NET OADate conversion (matches Excel 1900 system)
                double expectedSerial = new DateTime(2023, 5, 15).ToOADate();

                // Retrieve the calculated value
                object actualValue = cell.Value;

                if (!(actualValue is double actualSerial))
                    throw new Exception($"Calculated value is not a double. Actual type: {actualValue?.GetType().FullName ?? "null"}");

                // Assert (allow a tiny epsilon due to floating‑point representation)
                const double epsilon = 1e-9;
                if (Math.Abs(actualSerial - expectedSerial) > epsilon)
                    throw new Exception($"DATE(2023,5,15) returned {actualSerial}, expected {expectedSerial}.");
            }
            catch (Exception ex)
            {
                throw new Exception("TestDateFunction_SimpleDate failed: " + ex.Message, ex);
            }
        }

        /// <summary>
        /// Verifies that DATE correctly handles month overflow (e.g., DATE(2023,13,1) => 2024‑01‑01).
        /// </summary>
        private static void TestDateFunction_MonthOverflow()
        {
            try
            {
                var workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cell cell = sheet.Cells["B2"];
                cell.Formula = "DATE(2023,13,1)"; // 13th month should roll over to Jan 2024

                workbook.CalculateFormula();

                double expectedSerial = new DateTime(2024, 1, 1).ToOADate();
                object actualValue = cell.Value;

                if (!(actualValue is double actualSerial))
                    throw new Exception($"Calculated value for month overflow is not a double. Actual type: {actualValue?.GetType().FullName ?? "null"}");

                const double epsilon = 1e-9;
                if (Math.Abs(actualSerial - expectedSerial) > epsilon)
                    throw new Exception($"DATE(2023,13,1) returned {actualSerial}, expected {expectedSerial}.");
            }
            catch (Exception ex)
            {
                throw new Exception("TestDateFunction_MonthOverflow failed: " + ex.Message, ex);
            }
        }

        /// <summary>
        /// Verifies that DATE correctly handles leap year dates (e.g., DATE(2020,2,29)).
        /// </summary>
        private static void TestDateFunction_LeapYear()
        {
            try
            {
                var workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cell cell = sheet.Cells["C3"];
                cell.Formula = "DATE(2020,2,29)";

                workbook.CalculateFormula();

                double expectedSerial = new DateTime(2020, 2, 29).ToOADate();
                object actualValue = cell.Value;

                if (!(actualValue is double actualSerial))
                    throw new Exception($"Calculated value for leap year is not a double. Actual type: {actualValue?.GetType().FullName ?? "null"}");

                const double epsilon = 1e-9;
                if (Math.Abs(actualSerial - expectedSerial) > epsilon)
                    throw new Exception($"DATE(2020,2,29) returned {actualSerial}, expected {expectedSerial}.");
            }
            catch (Exception ex)
            {
                throw new Exception("TestDateFunction_LeapYear failed: " + ex.Message, ex);
            }
        }
    }
}
