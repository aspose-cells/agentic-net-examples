using System;
using Aspose.Cells;

namespace IFNADemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Set A1 to an error value (#N/A) using the NA() function
                // This will cause IFNA to evaluate the fallback argument
                sheet.Cells["A1"].Formula = "=NA()";

                // Write the IFNA formula in B1: if A1 is an error, return "fallback"
                sheet.Cells["B1"].Formula = "=IFNA(A1, \"fallback\")";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the result from B1
                Cell resultCell = sheet.Cells["B1"];
                Console.WriteLine("Result of IFNA(A1, \"fallback\"): " + resultCell.StringValue);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}