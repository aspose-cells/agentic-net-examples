// Title: Evaluate a single complex Excel formula with Worksheet.CalculateFormula in Aspose.Cells for .NET without full worksheet recalculation
// Common Searches: Aspose.Cells C# evaluate a single Excel formula without triggering full sheet calculation | How to use Worksheet.CalculateFormula to get result of a CONCATENATE IF SUM formula | CalculateFormula method example for complex formula evaluation in .NET | Retrieve Excel formula result on the fly with Aspose.Cells without saving the workbook | C# in‑memory evaluation of Excel formulas using Aspose.Cells CalculateFormula
// Tags: Worksheet.CalculateFormula single formula evaluation | complex Excel formula evaluation Aspose.Cells | avoid full worksheet recalculation Aspose.Cells | C# dynamic formula result Aspose.Cells | in‑memory formula calculation Aspose.Cells .NET

using System;
using Aspose.Cells;

namespace CalculateFormulaDemo
{
    // The example creates a workbook, fills cells A1:A5 and B1, defines a complex formula using SUM, IF, CONCATENATE, and TEXT, and calls Worksheet.CalculateFormula to evaluate it instantly without a full worksheet recalculation. It prints the result, shows that unrelated cells remain unchanged, and saves the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data that the formula will reference
            // A1:A5 will contain numeric values
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(25);
            sheet.Cells["A3"].PutValue(30);
            sheet.Cells["A4"].PutValue(20);
            sheet.Cells["A5"].PutValue(15);

            // B1 will contain a text value used in the formula
            sheet.Cells["B1"].PutValue("Completed");

            // Define a complex formula that uses several functions:
            // - SUM to total A1:A5
            // - IF to decide a label based on the sum
            // - CONCATENATE to combine the label with the status in B1
            // - TEXT to format the sum as a number with two decimals
            string complexFormula = "=CONCATENATE(" +
                                    "IF(SUM(A1:A5)>100, \"High\", \"Low\"), \" - \", " +
                                    "B1, \" (Total: \", TEXT(SUM(A1:A5), \"0.00\"), \")\")";

            try
            {
                // Evaluate the formula without triggering a full worksheet calculation
                object result = sheet.CalculateFormula(complexFormula);

                // The result can be of type string, double, etc. In this case we expect a string.
                Console.WriteLine("Evaluated formula result: " + result);
            }
            catch (Exception ex)
            {
                // If the formula is invalid or another error occurs, report it.
                Console.WriteLine("Error evaluating formula: " + ex.Message);
            }

            // Demonstrate that the worksheet itself has not been fully recalculated.
            // The cell B2 is empty and has no formula; its value should remain null.
            Console.WriteLine("Cell B2 value after single formula evaluation: " +
                              (sheet.Cells["B2"].Value ?? "null"));

            // Optionally, save the workbook to verify that no additional calculations were performed.
            // The result of the evaluated formula is not written to any cell unless you assign it.
            workbook.Save("CalculateFormulaDemo.xlsx", SaveFormat.Xlsx);
        }
    }
}
