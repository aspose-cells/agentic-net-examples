// Title: Calculate the sum of a workbook‑scoped named range with a formula using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create workbook scoped named range and sum it | How to reference a named range in a formula with Aspose.Cells for .NET | Programmatically add a named range and use SUM in Aspose.Cells C# example | Calculate Excel formulas after defining named ranges using Aspose.Cells | Save workbook after summing a named range with Aspose.Cells in C#
// Tags: workbook scoped named range sum Aspose.Cells | define named range programmatically C# Aspose.Cells | use SUM formula with named range Aspose.Cells | force formula calculation Aspose.Cells .NET | save workbook as xlsx Aspose.Cells C# | populate cells and create named range Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, defines a workbook‑scoped named range "MyRange" that points to cells A1:A5 on the "Data" sheet, inserts the formula "=SUM(MyRange)" into cell B1, forces calculation of all formulas, outputs the resulting sum, and saves the workbook as NamedRangeSum.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "Data";

        // Populate cells A1:A5 with numeric values
        sheet.Cells["A1"].PutValue(10);
        sheet.Cells["A2"].PutValue(20);
        sheet.Cells["A3"].PutValue(30);
        sheet.Cells["A4"].PutValue(40);
        sheet.Cells["A5"].PutValue(50);

        // Add a workbook‑scoped named range called "MyRange" that refers to A1:A5 on the "Data" sheet
        int nameIndex = workbook.Worksheets.Names.Add("MyRange");
        Name myRange = workbook.Worksheets.Names[nameIndex];
        myRange.RefersTo = "=Data!$A$1:$A$5";

        // Use the named range in a formula to calculate its sum
        sheet.Cells["B1"].Formula = "=SUM(MyRange)";

        // Force calculation of all formulas in the workbook
        workbook.CalculateFormula();

        // Output the result of the sum
        Console.WriteLine("Sum of MyRange: " + sheet.Cells["B1"].Value);

        // Save the workbook to a file
        workbook.Save("NamedRangeSum.xlsx");
    }
}
