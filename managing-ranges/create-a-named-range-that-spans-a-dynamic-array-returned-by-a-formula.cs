// Title: Define a named range for a SEQUENCE dynamic array spill (A1#) using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create named range for a SEQUENCE spill range | how to reference a dynamic array spill (A1#) with a name in Aspose.Cells | C# code to set SEQUENCE formula and use named range in SUM with Aspose.Cells | define a named range for a dynamic array in an Excel workbook using Aspose.Cells for .NET | save workbook that contains a dynamic array named range with Aspose.Cells
// Tags: set dynamic array formula Aspose.Cells C# | create named range for spill range A1# Aspose.Cells | reference SEQUENCE spill range with named range | calculate sum of dynamic array using named range Aspose.Cells | save workbook with dynamic array named range xlsx

using System;
using Aspose.Cells;

namespace DynamicArrayNamedRangeDemo
{
    // The example creates a new workbook, inserts a SEQUENCE dynamic array formula in cell A1 that spills to A1:A5, defines a named range "MyDynamicRange" that points to the spill range using the A1# syntax, uses that name in a SUM formula in B1, calculates all formulas, prints verification details, and saves the workbook as DynamicArrayNamedRange.xlsx.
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
                // 1. Insert a dynamic array formula (SEQUENCE) that spills
                // ------------------------------------------------------------
                // The formula will generate a vertical array of numbers 1..5
                // and spill from cell A1 into A1:A5 (A1# denotes the spill range)
                Cell startCell = sheet.Cells["A1"];
                string dynamicFormula = "=SEQUENCE(5)";
                // SetDynamicArrayFormula(string formula, FormulaParseOptions options, bool isArrayFormula)
                startCell.SetDynamicArrayFormula(dynamicFormula, new FormulaParseOptions(), true);

                // ------------------------------------------------------------
                // 2. Create a named range that refers to the spill range (A1#)
                // ------------------------------------------------------------
                // Add a new name to the workbook's name collection
                int nameIndex = workbook.Worksheets.Names.Add("MyDynamicRange");
                Name dynamicRangeName = workbook.Worksheets.Names[nameIndex];
                // RefersTo must be a valid A1‑style reference; the # symbol
                // tells Excel/Aspose that it is a dynamic array spill range.
                dynamicRangeName.RefersTo = $"=Data!$A$1#";

                // ------------------------------------------------------------
                // 3. Use the named range in another formula (e.g., SUM)
                // ------------------------------------------------------------
                sheet.Cells["B1"].Formula = "=SUM(MyDynamicRange)";

                // Calculate all formulas so that B1 gets the correct value
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 4. Output some verification info to the console
                // ------------------------------------------------------------
                Console.WriteLine("Dynamic array formula placed in A1:");
                Console.WriteLine($"  Formula: {startCell.Formula}");
                Console.WriteLine("Spill range (A1#) values:");
                for (int row = 0; row < 5; row++)
                {
                    Console.WriteLine($"  A{row + 1} = {sheet.Cells[row, 0].Value}");
                }

                Console.WriteLine($"Named range \"MyDynamicRange\" refers to: {dynamicRangeName.RefersTo}");
                Console.WriteLine($"SUM of the dynamic range (B1) = {sheet.Cells["B1"].Value}");

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "DynamicArrayNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
