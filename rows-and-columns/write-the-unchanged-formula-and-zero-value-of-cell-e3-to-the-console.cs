// Title: Read the original formula and its evaluated zero value from cell E3 and print them to the console using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get original formula string from a cell after calculation | How to display both formula text and calculated result of a cell in a .NET console application | Retrieve formula and numeric value of Excel cell E3 using Aspose.Cells API | Read unchanged formula of a zero‑value cell with Aspose.Cells for .NET | Print Excel cell formula and evaluated value to console in C#
// Tags: read cell formula Aspose.Cells | calculate cell value Aspose.Cells | output Excel data to console C# | set zero formula Aspose.Cells | access specific cell by address Aspose.Cells

using System;
using Aspose.Cells;

// The example creates an in‑memory workbook, assigns the formula "=0" to cell E3, forces calculation, then reads the stored formula text and the resulting numeric value, and finally writes both pieces of information to the console.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (in-memory, no file needed)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Target cell E3 (row index 2, column index 4)
            Cell targetCell = worksheet.Cells["E3"];

            // Set a formula that evaluates to zero.
            // The formula string is stored unchanged in the cell.
            targetCell.Formula = "=0";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Retrieve the unchanged formula text
            string unchangedFormula = targetCell.Formula;

            // Retrieve the calculated value (should be zero)
            double zeroValue = targetCell.DoubleValue;

            // Output results to the console
            Console.WriteLine("Unchanged Formula in E3: " + unchangedFormula);
            Console.WriteLine("Calculated Value in E3: " + zeroValue);
        }
        catch (Exception ex)
        {
            // Any unexpected error will be printed to the console
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}
