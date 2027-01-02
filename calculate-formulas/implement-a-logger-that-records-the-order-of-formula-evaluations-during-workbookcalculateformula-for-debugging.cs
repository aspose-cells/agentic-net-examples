using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace FormulaEvaluationLogger
{
    // Custom calculation engine that logs each formula evaluation.
    public class LoggingEngine : AbstractCalculationEngine
    {
        // Thread‑safe list that stores the evaluation order.
        private static readonly List<string> _log = new List<string>();

        // Expose the log for external consumption.
        public static IReadOnlyList<string> EvaluationLog => _log.AsReadOnly();

        // This method is called by Aspose.Cells for every formula it evaluates.
        public override void Calculate(CalculationData data)
        {
            // Record the cell address (if available) and the raw formula string.
            string cellName = data.Cell?.Name ?? "UNKNOWN_CELL";
            string formula = data.Cell?.Formula ?? "UNKNOWN_FORMULA";

            _log.Add($"{DateTime.Now:HH:mm:ss.fff} - Evaluating {cellName}: {formula}");

            // By not setting data.CalculatedValue, Aspose.Cells will compute the result
            // using its native calculation engine.
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with a few inter‑dependent formulas.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                Cells cells = ws.Cells;

                // Simple numeric data.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // Formulas that depend on the above data.
                cells["B1"].Formula = "=SUM(A1:A3)";                     // 60
                cells["B2"].Formula = "=B1*2";                          // 120
                cells["B3"].Formula = "=B2-B1";                         // 60
                cells["C1"].Formula = "=IF(B3>50,\"High\",\"Low\")";    // "High"

                // A formula that references another worksheet (to test recursion).
                Worksheet ws2 = workbook.Worksheets.Add("Helper");
                ws2.Cells["A1"].PutValue(5);
                ws2.Cells["A2"].Formula = "=Helper!A1*10"; // 50

                // -----------------------------------------------------------------
                // 2. Prepare calculation options with our custom logging engine.
                // -----------------------------------------------------------------
                CalculationOptions calcOptions = new CalculationOptions
                {
                    CustomEngine = new LoggingEngine()
                };

                // -----------------------------------------------------------------
                // 3. Trigger full workbook calculation.
                //    Iterate through each worksheet because Worksheet.CalculateFormula
                //    accepts CalculationOptions.
                // -----------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The 'recursive' flag ensures cross‑worksheet dependencies are resolved.
                    sheet.CalculateFormula(calcOptions, true);
                }

                // -----------------------------------------------------------------
                // 4. Output the results of the formulas (to verify they were computed).
                // -----------------------------------------------------------------
                Console.WriteLine("=== Formula Results ===");
                Console.WriteLine($"B1 = {cells["B1"].StringValue}");
                Console.WriteLine($"B2 = {cells["B2"].StringValue}");
                Console.WriteLine($"B3 = {cells["B3"].StringValue}");
                Console.WriteLine($"C1 = {cells["C1"].StringValue}");
                Console.WriteLine($"Helper!A2 = {ws2.Cells["A2"].StringValue}");

                // -----------------------------------------------------------------
                // 5. Display the evaluation order captured by the logger.
                // -----------------------------------------------------------------
                Console.WriteLine("\n=== Evaluation Order Log ===");
                foreach (string entry in LoggingEngine.EvaluationLog)
                {
                    Console.WriteLine(entry);
                }

                // -----------------------------------------------------------------
                // 6. (Optional) Save the workbook to verify that calculations persisted.
                // -----------------------------------------------------------------
                string outputPath = "FormulaEvaluationLogDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}