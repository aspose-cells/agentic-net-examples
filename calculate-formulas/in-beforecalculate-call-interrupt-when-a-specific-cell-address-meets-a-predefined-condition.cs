using System;
using Aspose.Cells;

namespace AsposeCellsInterruptDemo
{
    /// <summary>
    /// Custom interrupt monitor that allows manual interruption of long‑running operations.
    /// </summary>
    public class InterruptMonitor : AbstractInterruptMonitor
    {
        private bool _interrupted;

        /// <summary>
        /// Triggers an interruption.
        /// </summary>
        public void Interrupt()
        {
            _interrupted = true;
        }

        /// <summary>
        /// Indicates whether an interruption has been requested.
        /// </summary>
        public override bool IsInterruptionRequested => _interrupted;
    }

    static class Program
    {
        [STAThread]
        static void Main()
        {
            try
            {
                // Create a new workbook in memory.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate data.
                sheet.Cells["A1"].PutValue(25);               // Condition: value > 10
                sheet.Cells["B1"].Formula = "=A1*2";          // Simple formula.

                // Attach the custom interrupt monitor.
                InterruptMonitor monitor = new InterruptMonitor();
                workbook.InterruptMonitor = monitor;

                // Check the condition before calculation.
                const string targetAddress = "A1";
                Cell targetCell = sheet.Cells[targetAddress];

                if (targetCell.Value != null && double.TryParse(targetCell.Value.ToString(), out double numericValue))
                {
                    if (numericValue > 10)
                    {
                        // Condition met – request interruption.
                        monitor.Interrupt();
                        Console.WriteLine(
                            $"Calculation interrupted because {targetAddress} = {numericValue} exceeds the threshold.");
                    }
                }

                // Attempt to calculate all formulas. The operation will be aborted if interrupted.
                workbook.CalculateFormula();

                // If not interrupted, display the result.
                if (!monitor.IsInterruptionRequested)
                {
                    Console.WriteLine($"Calculation completed. B1 = {sheet.Cells["B1"].Value}");
                }
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                // Expected interruption exception.
                Console.WriteLine("Operation was successfully interrupted.");
            }
            catch (Exception ex)
            {
                // General error handling.
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}