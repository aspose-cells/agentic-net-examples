// Title: How to extract the text of a complex array formula using FORMULATEXT in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# retrieve formula string of an array formula for debugging | Use FORMULATEXT in Aspose.Cells to display the original Excel formula | Get Excel cell formula as text with Aspose.Cells .NET API | Debug complex array formulas in Aspose.Cells by reading the formula text | How to read the formula of a cell after setting it in Aspose.Cells
// Tags: FORMULATEXT function Aspose.Cells .NET | extract cell formula text C# | debug array formula Aspose.Cells | retrieve Excel formula string using Aspose.Cells | calculate workbook formulas Aspose.Cells | save workbook as XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace FormulaTextDemo
{
    // The example creates a workbook, assigns a complex array formula to cell A1, uses the FORMULATEXT function in cell B1 to obtain the formula's textual representation, calculates all formulas, prints the original formula, the FORMULATEXT result, and the evaluated value of A1, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Define a complex array formula.
                //    Example: Sum of products where the product of two constant
                //    arrays is greater than 5.
                //    Formula: =SUM(IF({1,2,3}*{4,5,6}>5,{1,2,3},0))
                // ------------------------------------------------------------
                string arrayFormula = "SUM(IF({1,2,3}*{4,5,6}>5,{1,2,3},0))";

                // Set the formula in cell A1. Aspose.Cells does not expose a
                // FormulaArray property; using the regular Formula property works
                // for demonstration purposes.
                Cell a1 = sheet.Cells["A1"];
                a1.Formula = "=" + arrayFormula;

                // ------------------------------------------------------------
                // 2. Use the FORMULATEXT function to retrieve the textual
                //    representation of the formula for debugging.
                //    Place the FORMULATEXT call in cell B1.
                // ------------------------------------------------------------
                Cell b1 = sheet.Cells["B1"];
                b1.Formula = "=FORMULATEXT(A1)";

                // ------------------------------------------------------------
                // 3. Calculate all formulas in the workbook.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 4. Output the results.
                // ------------------------------------------------------------
                Console.WriteLine("Formula placed in A1:");
                Console.WriteLine("  " + a1.Formula); // Shows the formula string (with leading '=')
                Console.WriteLine();

                Console.WriteLine("Result of FORMULATEXT(A1) in B1:");
                Console.WriteLine("  " + b1.StringValue);
                Console.WriteLine();

                // Also display the evaluated result of the formula (optional)
                Console.WriteLine("Evaluated result of the formula (A1):");
                Console.WriteLine("  " + a1.Value);
                Console.WriteLine();

                // ------------------------------------------------------------
                // 5. Save the workbook for visual inspection (optional)
                // ------------------------------------------------------------
                string outFile = "FormulaTextDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outFile}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
