// Title: Use Aspose.Cells C# Cell.Calculate to evaluate a SUM formula that references a named range
// Common Searches: how to calculate a SUM formula that references a named range using Aspose.Cells in C# | Aspose.Cells C# evaluate formula after defining a workbook named range | programmatically trigger calculation of named range formulas with Aspose.Cells .NET | C# Aspose.Cells calculate all formulas after adding a named range | example of using Cell.Calculate to compute SUM(MyRange) in Aspose.Cells
// Tags: Cell.Calculate named range evaluation | Aspose.Cells SUM named range | C# define workbook named range | Aspose.Cells calculate all formulas | Excel named range calculation .NET

using System;
using Aspose.Cells;

// The example creates a new Workbook, fills cells A1‑A3 with numeric values, defines a named range "MyRange" that points to those cells, assigns the formula "=SUM(MyRange)" to cell B1, calls workbook.CalculateFormula() to evaluate all formulas, reads the computed result from B1, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some numeric data in column A
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            sheet.Cells["A3"].PutValue(30);

            // Define a named range that refers to the cells we just filled
            int nameIdx = workbook.Worksheets.Names.Add("MyRange");
            Name myRange = workbook.Worksheets.Names[nameIdx];
            myRange.RefersTo = "=Sheet1!$A$1:$A$3";
            Console.WriteLine($"Named range \"MyRange\" refers to: {myRange.RefersTo}");

            // Write a formula that uses the named range
            Cell formulaCell = sheet.Cells["B1"];
            formulaCell.Formula = "=SUM(MyRange)";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Retrieve the calculated result
            object result = formulaCell.Value;
            Console.WriteLine($"Result of formula \"{formulaCell.Formula}\": {result}");

            // Save the workbook (optional, but useful for visual verification)
            string outFile = "NamedRangeCalculateDemo.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outFile}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
