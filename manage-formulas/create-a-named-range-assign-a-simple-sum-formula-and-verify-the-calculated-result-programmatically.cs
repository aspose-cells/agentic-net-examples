// Title: Create a named range, set a SUM formula, and programmatically verify the result using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# define named range and calculate SUM | How to add a named range and use it in a SUM formula with Aspose.Cells | C# verify formula result after CalculateFormula in Aspose.Cells | Retrieve calculated cell value from workbook using Aspose.Cells .NET | Programmatic validation of SUM(MyRange) in Aspose.Cells example
// Tags: named range creation with Aspose.Cells .NET | assign SUM formula to cell using Aspose.Cells | calculate workbook formulas programmatically Aspose.Cells | retrieve double value from calculated cell Aspose.Cells | validate formula result C# Aspose.Cells | save workbook as XLSX after formula evaluation Aspose.Cells

using System;
using Aspose.Cells;

namespace NamedRangeSumDemo
{
    // The example demonstrates how to create a new Workbook, populate cells A1:A3 with numbers, define a named range "MyRange" that references those cells, assign the formula "=SUM(MyRange)" to cell B1, trigger calculation with CalculateFormula(), read the computed double value from B1, compare it against the expected sum (60) using a tolerance check, output verification details, and finally save the workbook as an XLSX file.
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

                // 2. Populate some sample numeric data in column A (A1:A3).
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // 3. Define a named range that refers to the populated cells.
                //    The Names collection is accessed via the Worksheets collection.
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRangeName = workbook.Worksheets.Names[nameIndex];
                // RefersTo must start with an equal sign and include the sheet name.
                myRangeName.RefersTo = "=Sheet1!$A$1:$A$3";

                // 4. Assign a SUM formula that uses the named range to cell B1.
                cells["B1"].Formula = "=SUM(MyRange)";

                // 5. Calculate all formulas in the workbook.
                workbook.CalculateFormula();

                // 6. Retrieve the calculated result from B1.
                double calculatedSum = cells["B1"].DoubleValue;

                // 7. Verify the result programmatically.
                double expectedSum = 10 + 20 + 30; // 60
                bool isCorrect = Math.Abs(calculatedSum - expectedSum) < 1e-9;

                // 8. Output the verification details.
                Console.WriteLine("Named Range: MyRange refers to " + myRangeName.RefersTo);
                Console.WriteLine("Formula in B1: " + cells["B1"].Formula);
                Console.WriteLine($"Calculated Sum (B1): {calculatedSum}");
                Console.WriteLine($"Expected Sum: {expectedSum}");
                Console.WriteLine("Verification: " + (isCorrect ? "PASS" : "FAIL"));

                // Optional: Save the workbook to inspect the result manually.
                workbook.Save("NamedRangeSumDemo.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                // Ensure any failure is reported rather than hidden.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
