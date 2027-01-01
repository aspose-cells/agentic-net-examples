using System;
using System.Diagnostics;
using Aspose.Cells;

namespace AsposeCellsMemoryProfiling
{
    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // Create a large workbook with many formulas and measure memory usage
                // using the default calculation engine.
                // -----------------------------------------------------------------
                Workbook wbDefault = new Workbook();
                Worksheet ws = wbDefault.Worksheets[0];
                const int rows = 5000;
                const int cols = 50;

                // Fill the sheet with numbers.
                for (int i = 0; i < rows; i++)
                {
                    for (int j = 0; j < cols; j++)
                    {
                        ws.Cells[i, j].PutValue(i + j);
                    }
                }

                // Add formulas that reference a range of cells.
                for (int i = 0; i < rows; i++)
                {
                    ws.Cells[i, cols].Formula = $"=SUM(A{i + 1}:{GetColumnName(cols)}{i + 1})";
                }

                // Measure memory usage for default calculation.
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long memBeforeDefault = GC.GetTotalMemory(true);
                wbDefault.CalculateFormula();

                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long memAfterDefault = GC.GetTotalMemory(true);
                long diffDefault = memAfterDefault - memBeforeDefault;
                Console.WriteLine($"Default engine memory increase: {diffDefault / 1024} KB");

                // -----------------------------------------------------------------
                // Repeat the process without a custom calculation engine.
                // (Custom engine support may not be available in the referenced version.)
                // -----------------------------------------------------------------
                Workbook wbSecond = new Workbook();
                Worksheet wsSecond = wbSecond.Worksheets[0];

                // Replicate the same data and formulas.
                for (int i = 0; i < rows; i++)
                {
                    for (int j = 0; j < cols; j++)
                    {
                        wsSecond.Cells[i, j].PutValue(i + j);
                    }
                }

                for (int i = 0; i < rows; i++)
                {
                    wsSecond.Cells[i, cols].Formula = $"=SUM(A{i + 1}:{GetColumnName(cols)}{i + 1})";
                }

                // Measure memory usage for the second calculation (default engine).
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long memBeforeSecond = GC.GetTotalMemory(true);
                wbSecond.CalculateFormula();

                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long memAfterSecond = GC.GetTotalMemory(true);
                long diffSecond = memAfterSecond - memBeforeSecond;
                Console.WriteLine($"Second calculation memory increase: {diffSecond / 1024} KB");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        // Helper method to convert a zero‑based column index to Excel column name (A, B, …, AA, AB, …).
        private static string GetColumnName(int index)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string name = string.Empty;
            int dividend = index + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                name = letters[modulo] + name;
                dividend = (dividend - modulo) / 26;
            }

            return name;
        }
    }

    // NOTE: The ICustomEngine interface is not available in the current Aspose.Cells version.
    // If a custom engine is required, ensure the library version supports it and uncomment the code below.

    /*
    public class ZeroEngine : ICustomEngine
    {
        // This method is called for each cell that needs to be calculated.
        // We simply set the cell's value to 0 and mark it as calculated.
        public void CalculateFormula(Cell cell)
        {
            cell.PutValue(0);
        }
    }
    */
}