using System;
using Aspose.Cells; // Main Aspose.Cells namespace

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate cells with sample numbers
            ws.Cells["A1"].PutValue(10);
            ws.Cells["A2"].PutValue(20);
            ws.Cells["A3"].PutValue(30);

            // Use the built‑in SUM function in a formula
            ws.Cells["B1"].Formula = "SUM(A1:A3)";

            // Calculate all formulas in the workbook
            wb.CalculateFormula();

            // Output the result of the SUM formula
            Console.WriteLine("Result of SUM(A1:A3): " + ws.Cells["B1"].Value);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}