using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook wb = new Workbook();

        // Access the first worksheet
        Worksheet ws = wb.Worksheets[0];

        // Set A1 to a #N/A error using NA() function
        ws.Cells["A1"].Formula = "=NA()";

        // Set B1 formula to IFNA(A1, "fallback")
        ws.Cells["B1"].Formula = "=IFNA(A1, \"fallback\")";

        // Calculate all formulas in the workbook
        wb.CalculateFormula();

        // Retrieve the result from B1
        string result = ws.Cells["B1"].StringValue;

        // Output the result
        Console.WriteLine($"Result of IFNA: {result}");
    }
}