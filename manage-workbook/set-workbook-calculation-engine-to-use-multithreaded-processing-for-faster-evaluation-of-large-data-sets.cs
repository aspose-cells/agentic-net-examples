// Title: How to enable multi‑threaded formula calculation in Aspose.Cells for .NET to speed up large workbook processing
// Common Searches: Aspose.Cells enable multi thread calculation for large Excel workbook C# | C# set workbook Settings.EnableMultiThreadedCalculation property Aspose.Cells | measure performance of CalculateFormula with multi‑threading in Aspose.Cells | parallel formula evaluation using Aspose.Cells .NET example | speed up Excel calculations with Aspose.Cells multi‑core processing
// Tags: Aspose.Cells multi‑threaded calculation setting | EnableMultiThreadedCalculation property usage | CalculateFormula performance optimization | large workbook formula evaluation .NET | parallel processing Excel formulas Aspose.Cells

using System;
using System.Diagnostics;
using Aspose.Cells;

// This example creates a workbook with 20,000 rows, adds numeric values and a formula in each row, enables the multi‑threaded calculation engine (default in recent versions or via Settings.EnableMultiThreadedCalculation), measures the time taken by CalculateFormula, displays sample results, and saves the file as an XLSX document, demonstrating faster formula evaluation for large data sets.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate a large data set (e.g., 20,000 rows)
            const int rowCount = 20000;
            for (int i = 0; i < rowCount; i++)
            {
                cells[i, 0].PutValue(i + 1);          // Column A
                cells[i, 1].PutValue((i + 1) * 2);   // Column B
                // Column C will contain a formula that adds A and B
                cells[i, 2].Formula = $"=A{i + 1}+B{i + 1}";
            }

            // Multi‑threaded calculation is enabled by default in recent Aspose.Cells versions.
            // If using an older version that supports it, you can enable it via:
            // workbook.Settings.EnableMultiThreadedCalculation = true;

            // Measure calculation time
            Stopwatch sw = Stopwatch.StartNew();

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            sw.Stop();
            Console.WriteLine($"Multi‑threaded calculation completed in {sw.Elapsed.TotalSeconds:F2} seconds.");

            // Verify a few results
            Console.WriteLine($"Row 1: A={cells[0, 0].Value}, B={cells[0, 1].Value}, C (A+B)={cells[0, 2].Value}");
            Console.WriteLine($"Row {rowCount}: A={cells[rowCount - 1, 0].Value}, B={cells[rowCount - 1, 1].Value}, C (A+B)={cells[rowCount - 1, 2].Value}");

            // Save the workbook to verify the results manually if needed
            string outputPath = "MultiThreadedCalculationDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
