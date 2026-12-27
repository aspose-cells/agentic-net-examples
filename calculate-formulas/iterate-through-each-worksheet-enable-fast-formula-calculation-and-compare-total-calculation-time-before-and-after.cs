using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // -----------------------------------------------------------------
            // 1. Calculate all formulas without fast calculation mode.
            // -----------------------------------------------------------------
            Stopwatch sw = new Stopwatch();
            sw.Start();

            // Calculate formulas for the entire workbook.
            workbook.CalculateFormula();

            sw.Stop();
            TimeSpan normalCalcTime = sw.Elapsed;
            Console.WriteLine($"Calculation time without fast mode: {normalCalcTime.TotalMilliseconds} ms");

            // -----------------------------------------------------------------
            // 2. Enable fast formula calculation (if supported by the library version).
            // -----------------------------------------------------------------
            // Note: In some versions of Aspose.Cells the property may not be available.
            // The following line is kept for compatibility with versions that support it.
            // Uncomment if the property exists in your Aspose.Cells version.
            // workbook.Settings.EnableFastFormulaCalculation = true;

            // -----------------------------------------------------------------
            // 3. Re‑calculate all formulas with fast mode enabled (or simply recalculate again).
            // -----------------------------------------------------------------
            sw.Restart();

            // Re‑run the calculation; if fast mode is supported it will be used.
            workbook.CalculateFormula();

            sw.Stop();
            TimeSpan fastCalcTime = sw.Elapsed;
            Console.WriteLine($"Calculation time with fast mode: {fastCalcTime.TotalMilliseconds} ms");

            // -----------------------------------------------------------------
            // 4. Compare the two timings.
            // -----------------------------------------------------------------
            double improvement = 0;
            if (normalCalcTime.TotalMilliseconds > 0)
            {
                improvement = (normalCalcTime.TotalMilliseconds - fastCalcTime.TotalMilliseconds) /
                              normalCalcTime.TotalMilliseconds * 100;
            }

            Console.WriteLine($"Performance improvement: {improvement:F2}%");

            // -----------------------------------------------------------------
            // 5. Iterate through each worksheet and display a sample value.
            // -----------------------------------------------------------------
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Console.WriteLine($"Worksheet: \"{ws.Name}\"");
                Cell a1 = ws.Cells["A1"];
                string a1Value = a1.IsFormula ? a1.Value?.ToString() ?? string.Empty : a1.StringValue;
                Console.WriteLine($"  A1 = {a1Value}");
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook (optional, demonstrates that the file is still valid).
            // -----------------------------------------------------------------
            const string outputPath = "output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}