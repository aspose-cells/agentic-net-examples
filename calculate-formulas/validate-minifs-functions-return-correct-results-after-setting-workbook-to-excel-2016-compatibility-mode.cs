using System;
using Aspose.Cells;

namespace MinIfsValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook (optional, for inspection)
            const string outputPath = "MinIfsValidation.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                //    Column A: Values to evaluate
                //    Column B: Criteria values
                //    We'll use the following data:
                //    A2 = 10, B2 = 6
                //    A3 = 3,  B3 = 4
                //    A4 = 7,  B4 = 8
                //    A5 = 2,  B5 = 2
                //    A6 = 5,  B6 = 5
                sheet.Cells["A2"].PutValue(10);
                sheet.Cells["B2"].PutValue(6);

                sheet.Cells["A3"].PutValue(3);
                sheet.Cells["B3"].PutValue(4);

                sheet.Cells["A4"].PutValue(7);
                sheet.Cells["B4"].PutValue(8);

                sheet.Cells["A5"].PutValue(2);
                sheet.Cells["B5"].PutValue(2);

                sheet.Cells["A6"].PutValue(5);
                sheet.Cells["B6"].PutValue(5);

                // 3. Insert the MINIFS formula
                //    Syntax: MINIFS(min_range, criteria_range1, criteria1, …)
                //    We want the minimum value in A2:A6 where the corresponding B value is >=5
                sheet.Cells["C2"].Formula = "=MINIFS(A2:A6,B2:B6,\">=5\")";

                // 4. Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // 5. Retrieve the calculated result
                double actualResult = sheet.Cells["C2"].DoubleValue;

                // 6. Determine the expected result manually
                //    Eligible rows (B >= 5): Row 2 (A=10), Row 4 (A=7), Row 6 (A=5)
                //    Minimum of {10,7,5} = 5
                double expectedResult = 5.0;

                // 7. Validate the result
                bool isCorrect = Math.Abs(actualResult - expectedResult) < 1e-9;

                Console.WriteLine("MINIFS Validation");
                Console.WriteLine("------------------");
                Console.WriteLine($"Expected Result : {expectedResult}");
                Console.WriteLine($"Actual Result   : {actualResult}");
                Console.WriteLine($"Test {(isCorrect ? "PASSED" : "FAILED")}");

                // 8. Save the workbook for manual inspection (optional)
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during validation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}