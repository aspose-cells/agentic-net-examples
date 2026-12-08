// Title: Create a named range for a dynamic array spill and use it in SUM/AVERAGE formulas with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range that points to a spilled array (B2#) | How to reference a dynamic array spill in subsequent formulas using Aspose.Cells | Refresh dynamic array formulas after adding a named range in Aspose.Cells .NET | Calculate workbook after using SORT dynamic array and named range in C#
// Tags: create named range referencing spill range B2# | assign RefersTo to dynamic array spill in Aspose.Cells | apply SUM to named range of spilled array C# | refresh dynamic array formulas programmatically Aspose.Cells | recalculate workbook after dynamic array operation C#

using System;
using System.IO;
using Aspose.Cells;

namespace DynamicArrayNamedRangeDemo
{
    // The example demonstrates how to create a new workbook, populate source data, insert a dynamic array formula (=SORT(A2:A6)) that spills into B2, define a named range 'SortedValues' that references the spill range (B2#), and then use that named range in SUM and AVERAGE formulas. It also shows how to refresh dynamic array formulas, recalculate the workbook, output the results, and save the file as DynamicArrayNamedRangeDemo.xlsx using Aspose.Cells for .NET.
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
                // 1. Populate source data that will be used by a dynamic array
                // ------------------------------------------------------------
                sheet.Cells["A2"].PutValue(10);
                sheet.Cells["A3"].PutValue(20);
                sheet.Cells["A4"].PutValue(30);
                sheet.Cells["A5"].PutValue(40);
                sheet.Cells["A6"].PutValue(50);

                // ------------------------------------------------------------
                // 2. Insert a dynamic array formula that spills into a range
                // ------------------------------------------------------------
                sheet.Cells["B2"].SetDynamicArrayFormula(
                    "=SORT(A2:A6)",
                    new FormulaParseOptions(),
                    true);

                // ------------------------------------------------------------
                // 3. Create a named range that points to the spill range (B2#)
                // ------------------------------------------------------------
                try
                {
                    // Add the name to the collection
                    int nameIndex = workbook.Worksheets.Names.Add("SortedValues");
                    // Set the reference to the spill range
                    Name namedRange = workbook.Worksheets.Names[nameIndex];
                    namedRange.RefersTo = $"'{sheet.Name}'!B2#";

                    Console.WriteLine("Named range 'SortedValues' created successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating named range: {ex.Message}");
                    return;
                }

                // ------------------------------------------------------------
                // 4. Use the named range in subsequent formulas
                // ------------------------------------------------------------
                sheet.Cells["D2"].Formula = "=SUM(SortedValues)";
                sheet.Cells["D3"].Formula = "=AVERAGE(SortedValues)";

                // ------------------------------------------------------------
                // 5. Refresh dynamic array formulas so that the spill is materialized
                // ------------------------------------------------------------
                workbook.RefreshDynamicArrayFormulas(true);

                // ------------------------------------------------------------
                // 6. Recalculate the whole workbook (ensures dependent formulas are up‑to‑date)
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 7. Output results to console for verification
                // ------------------------------------------------------------
                Console.WriteLine("Spill values (SortedValues):");
                for (int row = 1; row <= 5; row++) // rows 2‑6 (zero‑based index 1‑5)
                {
                    Cell c = sheet.Cells[row, 1]; // column B (index 1)
                    Console.WriteLine($"B{row + 1}: {c.Value}");
                }

                Console.WriteLine($"Sum (D2): {sheet.Cells["D2"].Value}");
                Console.WriteLine($"Average (D3): {sheet.Cells["D3"].Value}");

                // ------------------------------------------------------------
                // 8. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "DynamicArrayNamedRangeDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
