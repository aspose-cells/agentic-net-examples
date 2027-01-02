using System;
using Aspose.Cells;

namespace ReferredAreaGetValueDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Data";

            // Populate a 2x2 range with sample numbers
            ws.Cells["A1"].PutValue(10);
            ws.Cells["A2"].PutValue(20);
            ws.Cells["B1"].PutValue(30);
            ws.Cells["B2"].PutValue(40);

            // Cell C1 will contain a formula that references the range A1:B2
            Cell formulaCell = ws.Cells["C1"];
            formulaCell.Formula = "=SUM(A1:B2)";

            // Force calculation so that precedents are resolved
            workbook.CalculateFormula();

            // Retrieve the referred areas (precedents) of the formula cell
            ReferredAreaCollection precedents = formulaCell.GetPrecedents();

            if (precedents == null || precedents.Count == 0)
            {
                Console.WriteLine("No precedents found for the formula cell.");
                return;
            }

            // Iterate through each referred area and demonstrate GetValue
            for (int i = 0; i < precedents.Count; i++)
            {
                ReferredArea area = precedents[i];
                Console.WriteLine($"Referred Area {i + 1}:");
                Console.WriteLine($"  Sheet      : {area.SheetName}");
                Console.WriteLine($"  Start Row  : {area.StartRow}");
                Console.WriteLine($"  Start Col  : {area.StartColumn}");
                Console.WriteLine($"  End Row    : {area.EndRow}");
                Console.WriteLine($"  End Col    : {area.EndColumn}");
                Console.WriteLine($"  IsArea     : {area.IsArea}");

                // Get the value at offset (0,0) – the top‑left cell of the area
                try
                {
                    object topLeft = area.GetValue(0, 0);
                    Console.WriteLine($"  Value at (0,0): {topLeft}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error retrieving (0,0): {ex.Message}");
                }

                // Demonstrate out‑of‑range offset handling
                try
                {
                    int outRowOffset = area.EndRow - area.StartRow + 1; // one row beyond the area
                    object outOfRange = area.GetValue(outRowOffset, 0);
                    Console.WriteLine($"  Out‑of‑range value: {outOfRange}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Expected error for out‑of‑range offset: {ex.Message}");
                }

                // Show all values in the area using GetValues()
                try
                {
                    object values = area.GetValues();
                    if (values is Array arr)
                    {
                        Console.WriteLine("  All values in the area:");
                        // The API may return a jagged array (object[][]) or a 2‑D array (object[,])
                        if (arr is object[,] multi)
                        {
                            for (int r = 0; r < multi.GetLength(0); r++)
                            {
                                for (int c = 0; c < multi.GetLength(1); c++)
                                {
                                    Console.Write($"{multi[r, c]}\t");
                                }
                                Console.WriteLine();
                            }
                        }
                        else if (arr is object[][] jagged)
                        {
                            foreach (var row in jagged)
                            {
                                foreach (var val in row)
                                    Console.Write($"{val}\t");
                                Console.WriteLine();
                            }
                        }
                    }
                    else
                    {
                        Console.WriteLine($"  Single value returned by GetValues(): {values}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error retrieving all values: {ex.Message}");
                }

                Console.WriteLine();
            }

            // Optionally save the workbook to verify the result
            try
            {
                string outPath = "ReferredAreaDemo.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}