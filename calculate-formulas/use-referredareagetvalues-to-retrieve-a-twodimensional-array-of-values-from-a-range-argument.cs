// Title: Retrieve a 2‑D array of cell values from a formula's precedent range using ReferredArea.GetValues in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get values from a formula's precedent range | How to use ReferredArea.GetValues to read a 2‑dimensional array | Example of extracting SUM formula referenced cells with Aspose.Cells | Handling null or #REF! result from ReferredArea.GetValues in .NET | Iterating over values returned by GetValues for an Excel range in C#
// Tags: extract range values Aspose.Cells .NET | retrieve formula precedents as 2D array | process object array returned by GetValues | calculate workbook formulas Aspose.Cells | handle #REF! errors in Aspose.Cells

using System;
using Aspose.Cells;

namespace ReferredAreaGetValuesDemo
{
    // The sample creates a workbook, fills cells A1:C3 with numbers 1‑9, adds a SUM formula in E1, calculates the workbook, obtains the formula's precedents via GetPrecedents(), selects the first ReferredArea, and calls GetValues() to fetch the referenced values. It then checks for null or #REF! results, determines whether the returned object is a 2‑D or 1‑D array, iterates and prints the values, handles single‑cell cases, and finally saves the workbook as ReferredAreaGetValuesDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate a 3x3 range with sample data
            worksheet.Cells["A1"].PutValue(1);
            worksheet.Cells["B1"].PutValue(2);
            worksheet.Cells["C1"].PutValue(3);
            worksheet.Cells["A2"].PutValue(4);
            worksheet.Cells["B2"].PutValue(5);
            worksheet.Cells["C2"].PutValue(6);
            worksheet.Cells["A3"].PutValue(7);
            worksheet.Cells["B3"].PutValue(8);
            worksheet.Cells["C3"].PutValue(9);

            // Place a formula that references the range A1:C3
            Cell formulaCell = worksheet.Cells["E1"];
            formulaCell.Formula = "=SUM(A1:C3)";

            // Calculate formulas (optional, but ensures workbook is up‑to‑date)
            workbook.CalculateFormula();

            // Retrieve the referred areas (precedents) of the formula cell
            ReferredAreaCollection referredAreas = formulaCell.GetPrecedents();

            if (referredAreas == null || referredAreas.Count == 0)
            {
                Console.WriteLine("No referred areas were found for the formula cell.");
                return;
            }

            // For demonstration we use the first referred area
            ReferredArea area = referredAreas[0];
            Console.WriteLine($"Referred area address: {area}");

            // Use GetValues() to obtain the values in the area
            object valuesObj = area.GetValues();

            // Process the returned object
            if (valuesObj == null)
            {
                Console.WriteLine("GetValues returned null.");
            }
            else if (valuesObj is string str && str == "#REF!")
            {
                Console.WriteLine("The referred area is invalid (#REF!).");
            }
            else if (valuesObj is Array arr)
            {
                // Determine whether the array is 2‑D (rectangular) or 1‑D (single row/column)
                if (arr.Rank == 2)
                {
                    int rows = arr.GetLength(0);
                    int cols = arr.GetLength(1);
                    Console.WriteLine($"Values ({rows} x {cols}):");
                    for (int r = 0; r < rows; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            Console.Write($"{arr.GetValue(r, c)}\t");
                        }
                        Console.WriteLine();
                    }
                }
                else if (arr.Rank == 1)
                {
                    Console.WriteLine("Values (single‑dimensional array):");
                    foreach (var v in arr)
                    {
                        Console.Write($"{v}\t");
                    }
                    Console.WriteLine();
                }
                else
                {
                    Console.WriteLine($"Unexpected array rank: {arr.Rank}");
                }
            }
            else
            {
                // Single cell case
                Console.WriteLine($"Single cell value: {valuesObj}");
            }

            // Save the workbook so you can inspect it if needed
            string outputPath = "ReferredAreaGetValuesDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
    }
}
