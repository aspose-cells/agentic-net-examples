// Title: Log formula evaluation steps and results during workbook calculation using Aspose.Cells for .NET
// Common Searches: how can I log each formula evaluation in Aspose.Cells C# | Aspose.Cells .NET capture calculated formula values during workbook.CalculateFormula | C# example to output formula and result after calculation with Aspose.Cells | record Excel formula evaluation callbacks using Aspose.Cells API | log formula evaluation progress in Aspose.Cells for .NET application
// Tags: Aspose.Cells log formula evaluation | C# workbook.CalculateFormula logging | output calculated cell values Aspose.Cells | record Excel formula results .NET | save workbook with logged formulas Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace FormulaEvaluationLogger
{
    // Placeholder logging engine (not used in this example because GridJs is unavailable).
    // Kept to preserve original structure.
    // The example creates a workbook, fills cells A1‑A3 with numbers, assigns formulas to B1‑B4, runs workbook.CalculateFormula, then logs each formula cell's address, original formula, and evaluated value to the console before saving the workbook as an XLSX file.
    public class LoggingEngine
    {
        // This method would be called for each function evaluation in GridJs.
        // Since GridJs is not referenced, it remains empty.
        public void Calculate(object data) { }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data & formulas.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Simple data
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // Formulas that use built‑in functions
                cells["B1"].Formula = "=SUM(A1:A3)";                     // Simple SUM
                cells["B2"].Formula = "=AVERAGE(A1:A3)";                 // AVERAGE
                cells["B3"].Formula = "=MAX(A1:A3)";                     // MAX
                cells["B4"].Formula = "=IF(A1>15, \"High\", \"Low\")";   // IF with text result

                // -----------------------------------------------------------------
                // 2. Calculate all formulas.
                // -----------------------------------------------------------------
                Console.WriteLine("Starting formula calculation with logging...\n");
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 3. Log each evaluated formula and its result.
                // -----------------------------------------------------------------
                Console.WriteLine("Calculated Values:");
                LogCellValue(cells, "B1");
                LogCellValue(cells, "B2");
                LogCellValue(cells, "B3");
                LogCellValue(cells, "B4");

                // -----------------------------------------------------------------
                // 4. Save the workbook with calculated results.
                // -----------------------------------------------------------------
                string outputPath = "LoggedFormulaWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            Console.WriteLine("\nProcessing completed. Press any key to exit.");
            Console.ReadKey();
        }

        // Helper method to log a cell's formula and its evaluated value.
        private static void LogCellValue(Cells cells, string address)
        {
            try
            {
                Cell cell = cells[address];
                Console.WriteLine($"{address} (Formula: {cell.Formula}) = {cell.Value}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read cell {address}: {ex.Message}");
            }
        }
    }
}
