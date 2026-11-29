// Title: Create a named range that references a dynamic array spill range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range for SEQUENCE spill range | reference dynamic array spill using # operator in Aspose.Cells .NET | refresh dynamic array formulas before assigning a named range Aspose.Cells | calculate sum of a dynamic array via a named range in C# Aspose.Cells | set RefersTo property to a spilled dynamic array range with Aspose.Cells
// Tags: named range for dynamic array spill Aspose.Cells | use # operator with Aspose.Cells named range | refresh dynamic array formulas .NET | assign RefersTo to spilled range Aspose.Cells | sum dynamic array via named range C#

using System;
using Aspose.Cells;

namespace DynamicArrayNamedRangeDemo
{
    // The example demonstrates how to create a workbook, fill source data, insert a SEQUENCE formula that spills into a range, refresh dynamic array formulas, define a named range that points to the spilled area using the # operator, use the named range in a SUM formula, calculate all formulas, and save the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file
            const string outputPath = "DynamicArrayNamedRange.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // ------------------------------------------------------------
            // 1. Prepare source data that the dynamic array will reference
            // ------------------------------------------------------------
            // Fill column A with numbers 1..10
            for (int i = 0; i < 10; i++)
            {
                sheet.Cells[i, 0].PutValue(i + 1);
            }

            // ------------------------------------------------------------
            // 2. Insert a dynamic array formula that spills into a range
            // ------------------------------------------------------------
            // Place the formula in cell C1. The formula creates a sequence
            // of 5 rows, starting at 100 and incrementing by 10.
            // The result will spill from C1:C5.
            Cell formulaCell = sheet.Cells["C1"];
            formulaCell.Formula = "=SEQUENCE(5,1,100,10)";

            // Refresh dynamic array formulas so the spill range is materialized.
            // The 'true' flag also calculates the values.
            workbook.RefreshDynamicArrayFormulas(true);

            // ------------------------------------------------------------
            // 3. Create a named range that points to the spilled range
            // ------------------------------------------------------------
            // The spilled range can be referenced using the # operator.
            // Example: =Data!$C$1#  (the # expands to the whole spill area)
            string spilledRef = $"='{sheet.Name}'!$C$1#";

            // Add a new name to the workbook's name collection
            int nameIndex = workbook.Worksheets.Names.Add("MyDynamicArray");
            Name dynamicName = workbook.Worksheets.Names[nameIndex];

            // Assign the RefersTo property to the spilled range reference
            dynamicName.RefersTo = spilledRef;

            // ------------------------------------------------------------
            // 4. Demonstrate usage of the named range in a formula
            // ------------------------------------------------------------
            // In cell E1 we will calculate the sum of the dynamic array via the name.
            sheet.Cells["E1"].Formula = "=SUM(MyDynamicArray)";
            // Ensure the formula is calculated
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 5. Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);

            // ------------------------------------------------------------
            // 6. Output information to the console
            // ------------------------------------------------------------
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine($"Dynamic array formula placed in {formulaCell.Name}.");
            Console.WriteLine($"Named range 'MyDynamicArray' refers to: {dynamicName.RefersTo}");
            Console.WriteLine($"Sum of the dynamic array (cell E1): {sheet.Cells["E1"].Value}");
        }
    }
}
