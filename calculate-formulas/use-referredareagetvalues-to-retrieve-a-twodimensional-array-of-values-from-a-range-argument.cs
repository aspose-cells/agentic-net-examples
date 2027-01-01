using System;
using Aspose.Cells;

namespace ReferredAreaGetValuesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Populate a rectangular range A1:B2 with sample data.
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["B1"].PutValue(30);
                sheet.Cells["B2"].PutValue(40);

                // ------------------------------------------------------------
                // 3. Add a formula that references the above range.
                //    The formula itself is not important – we only need a cell
                //    that has a precedent range so we can retrieve it.
                // ------------------------------------------------------------
                Cell formulaCell = sheet.Cells["C1"];
                formulaCell.Formula = "=SUM(A1:B2)";

                // ------------------------------------------------------------
                // 4. Ensure all formulas are calculated before we read values.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 5. Get the collection of referred areas (precedents) for the
                //    formula cell. This collection contains ReferredArea objects.
                // ------------------------------------------------------------
                ReferredAreaCollection precedents = formulaCell.GetPrecedents();

                if (precedents == null || precedents.Count == 0)
                {
                    Console.WriteLine("No precedent areas were found for the formula cell.");
                    return;
                }

                // ------------------------------------------------------------
                // 6. Take the first referred area (the range A1:B2) and retrieve
                //    its values using GetValues().
                // ------------------------------------------------------------
                ReferredArea area = precedents[0];
                Console.WriteLine($"Referred Area: {area}"); // e.g., Sheet1!A1:B2

                object rawValues = area.GetValues(); // Returns object, could be a 2‑D array or a single value.

                // ------------------------------------------------------------
                // 7. Process the returned object.
                //    - If the area is a single cell, rawValues is the cell value.
                //    - If the area spans multiple cells, rawValues is a 2‑D array.
                // ------------------------------------------------------------
                if (rawValues == null)
                {
                    Console.WriteLine("GetValues returned null.");
                }
                else if (rawValues is string && (string)rawValues == "#REF!")
                {
                    Console.WriteLine("The referred area is invalid (#REF!).");
                }
                else if (rawValues is object[,] multiArray) // Standard 2‑D rectangular array.
                {
                    Console.WriteLine("\nValues retrieved as object[,]:");
                    PrintTwoDimensionalArray(multiArray);
                }
                else if (rawValues is object[][] jaggedArray) // Some versions return jagged arrays.
                {
                    Console.WriteLine("\nValues retrieved as object[][]:");
                    PrintJaggedArray(jaggedArray);
                }
                else
                {
                    // Single cell case.
                    Console.WriteLine($"\nSingle cell value: {rawValues}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Prints a rectangular object[,] array in a grid format.
        /// </summary>
        private static void PrintTwoDimensionalArray(object[,] array)
        {
            int rows = array.GetLength(0);
            int cols = array.GetLength(1);

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    Console.Write($"{array[r, c]}\t");
                }
                Console.WriteLine();
            }
        }

        /// <summary>
        /// Prints a jagged object[][] array in a grid format.
        /// </summary>
        private static void PrintJaggedArray(object[][] array)
        {
            foreach (object[] row in array)
            {
                foreach (object cell in row)
                {
                    Console.Write($"{cell}\t");
                }
                Console.WriteLine();
            }
        }
    }
}