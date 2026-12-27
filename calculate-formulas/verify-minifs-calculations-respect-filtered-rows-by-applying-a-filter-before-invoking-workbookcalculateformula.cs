using System;
using Aspose.Cells;

namespace MinIfsFilteredRowsVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                // Header row
                sheet.Cells["A1"].PutValue("Value");
                sheet.Cells["B1"].PutValue("Category");

                // Data rows (A2:A6 and B2:B6)
                double[] values = { 10, 20, 5, 30, 15 };
                string[] categories = { "X", "Y", "X", "Y", "X" };

                for (int i = 0; i < values.Length; i++)
                {
                    int row = i + 1; // because rows are 0‑based and row 0 is header
                    sheet.Cells[row, 0].PutValue(values[i]);      // Column A
                    sheet.Cells[row, 1].PutValue(categories[i]); // Column B
                }

                // 3. Insert MINIFS formula in C1
                // Formula: =MINIFS(A2:A6, B2:B6, "X")
                sheet.Cells["C1"].Formula = "=MINIFS(A2:A6,B2:B6,\"X\")";

                // 4. Apply an AutoFilter on the header row covering columns A and B
                // Define the filter range (header row + data rows) as a string
                sheet.AutoFilter.Range = "A1:B6";

                // 5. Add a filter on column B (index 1) to show only rows where Category = "X"
                sheet.AutoFilter.Filter(1, "X"); // column index 1 corresponds to column B
                sheet.AutoFilter.Refresh();      // Apply the filter

                // 6. Force calculation of all formulas after the filter is applied
                workbook.CalculateFormula();

                // 7. Retrieve the calculated result from C1
                object resultObj = sheet.Cells["C1"].Value;
                double result = 0;
                if (resultObj is double d)
                {
                    result = d;
                }
                else if (resultObj is int i)
                {
                    result = i;
                }
                else
                {
                    Console.WriteLine("Unexpected result type: " + resultObj?.GetType().FullName);
                    return;
                }

                // 8. Compute the expected minimum manually (only rows with Category "X")
                double expected = double.MaxValue;
                for (int i = 0; i < values.Length; i++)
                {
                    if (categories[i] == "X" && values[i] < expected)
                    {
                        expected = values[i];
                    }
                }

                // 9. Output verification result
                Console.WriteLine($"Calculated MINIFS result: {result}");
                Console.WriteLine($"Expected MINIFS result (filtered rows only): {expected}");

                if (Math.Abs(result - expected) < 1e-9)
                {
                    Console.WriteLine("PASS: MINIFS respects filtered rows.");
                }
                else
                {
                    Console.WriteLine("FAIL: MINIFS does NOT respect filtered rows.");
                }

                // Optional: Save the workbook for visual inspection
                // workbook.Save("MinIfsFilteredRowsDemo.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during verification:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}