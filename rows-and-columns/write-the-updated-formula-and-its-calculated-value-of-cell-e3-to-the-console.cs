// Title: Update cell E3 with a SUM formula and display its formula and calculated value using Aspose.Cells for .NET (C#)
// Common Searches: c# aspocells set formula for a range and get the result | how to retrieve evaluated value of a cell after workbook.CalculateFormula in Aspose.Cells | printing cell formula and value to console with Aspose.Cells .NET | using Aspose.Cells to sum A1:D2 and read the computed total in C# | Aspose.Cells example for updating cell formula and reading its value programmatically
// Tags: Aspose.Cells set cell formula C# | Aspose.Cells calculate workbook formulas | Aspose.Cells read evaluated cell value | Aspose.Cells SUM range formula | Aspose.Cells console output cell result

using System;
using Aspose.Cells;

// Demonstrates how to assign a SUM(A1:D2) formula to cell E3, trigger workbook.CalculateFormula, and print both the formula string and its evaluated result to the console using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Populate some sample data that the formula will use
        cells["A1"].PutValue(10);
        cells["B1"].PutValue(20);
        cells["C1"].PutValue(30);
        cells["D1"].PutValue(40);
        cells["A2"].PutValue(5);
        cells["B2"].PutValue(15);
        cells["C2"].PutValue(25);
        cells["D2"].PutValue(35);

        // Update the formula in cell E3
        cells["E3"].Formula = "=SUM(A1:D2)";

        // Calculate all formulas in the workbook
        workbook.CalculateFormula();

        // Retrieve the formula string and its calculated value
        string updatedFormula = cells["E3"].Formula;
        object calculatedValue = cells["E3"].Value;

        // Output the results to the console
        Console.WriteLine($"Cell E3 Formula: {updatedFormula}");
        Console.WriteLine($"Cell E3 Calculated Value: {calculatedValue}");
    }
}
