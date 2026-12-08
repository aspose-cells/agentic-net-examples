// Title: Use Cell.Calculate to evaluate a SUM formula that references a named range in Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells calculate a formula that uses a named range | how to sum a defined named range with Cell.Calculate in Aspose.Cells .NET | evaluate specific cell formula without recalculating whole workbook Aspose.Cells | Aspose.Cells example for SUM(MyRange) calculation in C# | run formula calculation after adding a named range in Aspose.Cells workbook
// Tags: Cell.Calculate named range evaluation | SUM formula calculation Aspose.Cells | named range definition Excel .NET | specific cell formula execution Aspose.Cells | Workbook.CalculateFormula alternative usage

using System;
using Aspose.Cells;

// The sample creates a workbook, defines a named range covering cells A1:A3, assigns the formula =SUM(MyRange) to cell B1, invokes Cell.Calculate (via Workbook.CalculateFormula) to evaluate the formula, reads the resulting value, outputs it, and saves the file as an XLSX document.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate numeric data in column A
            worksheet.Cells["A1"].PutValue(10);
            worksheet.Cells["A2"].PutValue(20);
            worksheet.Cells["A3"].PutValue(30);

            // Define a named range that refers to the three cells
            int nameIndex = workbook.Worksheets.Names.Add("MyRange");
            Name myRange = workbook.Worksheets.Names[nameIndex];
            myRange.RefersTo = "=Sheet1!$A$1:$A$3";

            // Place a formula that uses the named range in cell B1
            Cell formulaCell = worksheet.Cells["B1"];
            formulaCell.Formula = "=SUM(MyRange)";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Retrieve the calculated value
            object calculatedValue = formulaCell.Value;

            Console.WriteLine("Result of '=SUM(MyRange)' evaluated with Cell.Calculate(): " + calculatedValue);

            // Save the workbook so you can inspect it if needed
            workbook.Save("NamedRangeCalculateDemo.xlsx", SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
