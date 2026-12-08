// Title: Read the calculated result of cell D5 after calling Workbook.CalculateFormula with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get value of a cell after workbook.CalculateFormula | How to read the result of a SUM formula in cell D5 using Aspose.Cells | Extract numeric output from a calculated cell in ASP.NET Core with Aspose.Cells | Retrieve evaluated cell value after calling Workbook.CalculateFormula in .NET | Aspose.Cells example for reading formula result from a specific cell
// Tags: Workbook.CalculateFormula cell extraction | Aspose.Cells evaluated formula output | C# numeric result from calculated cell | SUM function evaluation with Aspose.Cells | retrieve D5 value after workbook calculation

using System;
using Aspose.Cells;

namespace AsposeCellsWorksheetCalculateDemo
{
    // The sample creates a workbook, places numbers in A1‑C1, assigns the formula =SUM(A1:C1) to D5, runs Workbook.CalculateFormula to evaluate all formulas, then reads the Value of D5, converts it to a double (handling int and string cases), and prints the calculated result.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();                     // creates an empty workbook
                Worksheet worksheet = workbook.Worksheets[0];           // get the default worksheet
                Cells cells = worksheet.Cells;                         // shortcut to the cells collection

                // -----------------------------------------------------------------
                // 2. Populate some cells with data that will be used in a formula.
                // -----------------------------------------------------------------
                cells["A1"].PutValue(10);      // A1 = 10
                cells["B1"].PutValue(20);      // B1 = 20
                cells["C1"].PutValue(30);      // C1 = 30

                // -----------------------------------------------------------------
                // 3. Set a formula in D5 that depends on the above cells.
                //    Example formula: =SUM(A1:C1)  => 10+20+30 = 60
                // -----------------------------------------------------------------
                cells["D5"].Formula = "=SUM(A1:C1)";

                // -----------------------------------------------------------------
                // 4. Calculate formulas for the entire workbook (covers this worksheet).
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 5. Retrieve the calculated result from D5.
                // -----------------------------------------------------------------
                object rawResult = cells["D5"].Value;
                double numericResult = 0;

                if (rawResult is double d)
                {
                    numericResult = d;
                }
                else if (rawResult is int i)
                {
                    numericResult = i;
                }
                else
                {
                    // Attempt to parse the string representation if not directly numeric.
                    if (!double.TryParse(Convert.ToString(rawResult), out numericResult))
                    {
                        Console.WriteLine("The result in D5 is not a numeric value.");
                    }
                }

                // -----------------------------------------------------------------
                // 6. Output the result.
                // -----------------------------------------------------------------
                Console.WriteLine($"Calculated value of cell D5: {numericResult}");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be displayed here.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
