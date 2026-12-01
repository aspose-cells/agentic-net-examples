// Title: Create a named range that points to a dynamic array spill and use it in SUM and AVERAGE formulas with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range for a SEQUENCE dynamic array spill | How to reference a spilled array using the # operator in Aspose.Cells formulas | Calculate sum of a dynamic array spill via named range in Aspose.Cells .NET | Refresh dynamic array formulas before using named ranges in Aspose.Cells | SetDynamicArrayFormula with SEQUENCE and retrieve values in C# Aspose.Cells
// Tags: named range for dynamic array spill Aspose.Cells | SetDynamicArrayFormula SEQUENCE Aspose.Cells | spill operator # reference Aspose.Cells | SUM formula with named range Aspose.Cells | RefreshDynamicArrayFormulas method Aspose.Cells | AVERAGE calculation using named range Aspose.Cells

using System;
using Aspose.Cells;

namespace DynamicArrayNamedRangeDemo
{
    // The example demonstrates how to insert a SEQUENCE dynamic array formula, refresh the spill, define a named range that references the spilled range using the # operator, and then apply SUM and AVERAGE formulas that use this named range. It recalculates the workbook, prints the spilled values and results, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // ------------------------------------------------------------
                // 1. Insert a dynamic array formula that spills into a range.
                //    We'll use SEQUENCE to generate numbers 1..5 starting at A1.
                // ------------------------------------------------------------
                // Set the dynamic array formula at A1.
                // The third parameter (true) indicates that the formula should be treated as a dynamic array.
                sheet.Cells["A1"].SetDynamicArrayFormula("=SEQUENCE(5)", new FormulaParseOptions(), true);

                // ------------------------------------------------------------
                // 2. Refresh dynamic array formulas so the spill range is materialized.
                //    This also calculates the values of the spilled cells.
                // ------------------------------------------------------------
                workbook.RefreshDynamicArrayFormulas(true);

                // ------------------------------------------------------------
                // 3. Create a named range that points to the spill range.
                //    The spill operator "#" returns the entire spilled range.
                //    The reference string must include the sheet name.
                // ------------------------------------------------------------
                // Add the name first, then set its reference.
                int nameIndex = workbook.Worksheets.Names.Add("MySpill");
                Name namedRange = workbook.Worksheets.Names[nameIndex];
                namedRange.RefersTo = $"{sheet.Name}!A1#";
                Console.WriteLine($"Named range 'MySpill' created with index {nameIndex}.");

                // ------------------------------------------------------------
                // 4. Use the named range in subsequent formulas.
                //    Example: calculate the sum and average of the spilled values.
                // ------------------------------------------------------------
                // Sum of the spilled values placed in B1
                sheet.Cells["B1"].Formula = "=SUM(MySpill)";
                // Average of the spilled values placed in B2
                sheet.Cells["B2"].Formula = "=AVERAGE(MySpill)";

                // Recalculate formulas (the dynamic array was already calculated,
                // but the new formulas need evaluation)
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 5. Output the results to the console for verification.
                // ------------------------------------------------------------
                Console.WriteLine("Spilled values (A1:A5):");
                for (int row = 0; row < 5; row++)
                {
                    Console.WriteLine($"A{row + 1}: {sheet.Cells[row, 0].Value}");
                }

                Console.WriteLine($"Sum (B1): {sheet.Cells["B1"].Value}");
                Console.WriteLine($"Average (B2): {sheet.Cells["B2"].Value}");

                // ------------------------------------------------------------
                // 6. Save the workbook to a file.
                // ------------------------------------------------------------
                string outputPath = "DynamicArrayNamedRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
