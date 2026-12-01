// Title: Retrieve a 2‑D array of cell values from a ReferredArea using GetValues() in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get values from a formula precedent range as a two dimensional array | ReferredArea.GetValues example returning object[,] or object[][] in .NET | How to handle #REF! result when using ReferredArea.GetValues in Aspose.Cells | Extract specific cell value with ReferredArea.GetValue offset parameters in C# | Read values from a summed range A1:B2 using Aspose.Cells ReferredArea API
// Tags: ReferredArea GetValues Aspose.Cells | extract 2D array from Excel range C# | handle #REF! error ReferredArea GetValues | ReferredArea GetValue offset C# | precedent range value extraction Aspose.Cells

using System;
using Aspose.Cells;

namespace ReferredAreaGetValuesDemo
{
    // The example creates a workbook, fills cells A1:B2 with numbers, adds a SUM formula in C1, calculates formulas, obtains the first precedent ReferredArea for the formula cell, and calls ReferredArea.GetValues() to retrieve the range values. It demonstrates handling the possible return types (#REF! string, single object, object[,] or object[][]) and shows how to read a specific cell using ReferredArea.GetValue with row/column offsets.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate a rectangular range A1:B2 with sample data.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["B1"].PutValue(30);
                sheet.Cells["B2"].PutValue(40);

                // -----------------------------------------------------------------
                // 3. Add a formula that references the whole range.
                //    The formula itself is not important for GetValues(); we only
                //    need a cell that has a precedent range.
                // -----------------------------------------------------------------
                Cell formulaCell = sheet.Cells["C1"];
                formulaCell.Formula = "=SUM(A1:B2)";

                // Ensure all formulas are calculated so that any dependent
                // values are up‑to‑date.
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 4. Retrieve the collection of referred areas (precedents) for the
                //    formula cell.
                // -----------------------------------------------------------------
                ReferredAreaCollection precedents = formulaCell.GetPrecedents();

                if (precedents == null || precedents.Count == 0)
                {
                    Console.WriteLine("No precedents were found for the formula cell.");
                    return;
                }

                // For demonstration we work with the first referred area.
                ReferredArea area = precedents[0];

                Console.WriteLine("Referred Area Details:");
                Console.WriteLine($"  Sheet Name : {area.SheetName}");
                Console.WriteLine($"  Start Row  : {area.StartRow}");
                Console.WriteLine($"  Start Col  : {area.StartColumn}");
                Console.WriteLine($"  End Row    : {area.EndRow}");
                Console.WriteLine($"  End Col    : {area.EndColumn}");
                Console.WriteLine($"  Is Area    : {area.IsArea}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // 5. Use GetValues() to obtain the values inside the area.
                //    The method returns:
                //      - "#REF!" (string) if the area is invalid,
                //      - a single object if the area is one cell,
                //      - a 2‑dimensional array (object[,] or object[][]) otherwise.
                // -----------------------------------------------------------------
                object rawValues = area.GetValues();

                // -----------------------------------------------------------------
                // 6. Interpret the returned object and print the values.
                // -----------------------------------------------------------------
                if (rawValues is string refError && refError == "#REF!")
                {
                    Console.WriteLine("The referred area is invalid (\"#REF!\").");
                }
                else if (rawValues is Array)
                {
                    // Aspose.Cells may return either object[,] (rectangular) or
                    // object[][] (jagged). Handle both.
                    if (rawValues is object[,] rectArray)
                    {
                        Console.WriteLine("Values in the referred area (object[,]):");
                        for (int r = 0; r < rectArray.GetLength(0); r++)
                        {
                            for (int c = 0; c < rectArray.GetLength(1); c++)
                            {
                                Console.Write($"{rectArray[r, c]}\t");
                            }
                            Console.WriteLine();
                        }
                    }
                    else if (rawValues is object[][] jaggedArray)
                    {
                        Console.WriteLine("Values in the referred area (object[][]):");
                        foreach (object[] row in jaggedArray)
                        {
                            foreach (object val in row)
                            {
                                Console.Write($"{val}\t");
                            }
                            Console.WriteLine();
                        }
                    }
                    else
                    {
                        // Fallback for any other array type.
                        Console.WriteLine("Values returned as an unexpected array type.");
                    }
                }
                else
                {
                    // Single cell case.
                    Console.WriteLine($"Single value returned: {rawValues}");
                }

                // -----------------------------------------------------------------
                // 7. Demonstrate GetValue(offsetRow, offsetColumn) on the same area.
                // -----------------------------------------------------------------
                object specific = area.GetValue(0, 1); // Row offset 0, column offset 1 => B1
                Console.WriteLine();
                Console.WriteLine($"Specific value at offset (0,1) -> B1: {specific}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
