// Title: C# example: define a named range, set a SUM formula, and programmatically verify the calculation with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to define a named range and use it in a SUM formula | programmatically calculate and validate a SUM formula that references a named range using Aspose.Cells | C# example for adding a named range and forcing formula evaluation in Aspose.Cells | retrieve and compare the calculated value of a cell after workbook calculation in Aspose.Cells .NET | how to force formula recalculation and read the result in Aspose.Cells for .NET
// Tags: Aspose.Cells named range definition C# | SUM formula using named range Aspose.Cells | programmatic formula calculation Aspose.Cells .NET | retrieve calculated cell value Aspose.Cells | force workbook calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace NamedRangeSumDemo
{
    // The sample creates a new Workbook, populates cells A1:A3 with numbers, defines a named range "MyRange" that points to those cells, assigns a SUM formula referencing the named range to cell B1, forces formula recalculation, reads the computed value, compares it to the expected sum (60) within a tolerance, and outputs success or failure.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate some numeric data that will be summed.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // 3. Define a named range that refers to the three cells above.
                //    The Add method returns the index of the newly created name.
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRangeName = workbook.Worksheets.Names[nameIndex];
                // RefersTo must start with an equal sign.
                myRangeName.RefersTo = "=Sheet1!$A$1:$A$3";

                // 4. Assign a SUM formula that uses the named range.
                cells["B1"].Formula = "=SUM(MyRange)";

                // 5. Force calculation of all formulas in the workbook.
                workbook.CalculateFormula();

                // 6. Retrieve the calculated result.
                object calculatedValue = cells["B1"].Value;
                double actualResult = Convert.ToDouble(calculatedValue);
                double expectedResult = 10 + 20 + 30; // 60

                // 7. Verify the result and output the verification status.
                const double Tolerance = 1e-9;
                if (Math.Abs(actualResult - expectedResult) <= Tolerance)
                {
                    Console.WriteLine($"SUCCESS: The SUM formula returned the expected value {actualResult}.");
                }
                else
                {
                    Console.WriteLine($"FAILURE: Expected {expectedResult} but got {actualResult}.");
                }

                // Optional: Save the workbook to inspect the result manually.
                // workbook.Save("NamedRangeSumDemo.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                // Any unexpected exception should be reported.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
