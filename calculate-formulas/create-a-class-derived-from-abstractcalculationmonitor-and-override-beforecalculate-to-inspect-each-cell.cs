using Aspose.Cells;
using System;
using System.IO;

namespace MyAsposeCellsApp
{
    // Custom calculation monitor that inspects each cell before it is calculated.
    // Note: The ICalculationMonitor interface is not available in the current Aspose.Cells version,
    // so this class is kept for reference but is not attached to the calculation engine.
    public class MyCalculationMonitor
    {
        // Called before a cell's formula is evaluated.
        public void BeforeCalculate(Cell cell)
        {
            try
            {
                // Example inspection: write cell address and its current value to the console.
                Console.WriteLine($"Before calculating cell {cell.Name}: Value = {cell.Value}");
                // Additional inspection or validation logic can be placed here.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in BeforeCalculate: {ex.Message}");
            }
        }

        // Called after a cell has been calculated.
        public void AfterCalculate(Cell cell)
        {
            try
            {
                // No custom post‑calculation logic required for this example.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in AfterCalculate: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                string inputPath = "input.xlsx";

                // Prevent FileNotFoundException by checking file existence.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file '{inputPath}' not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // If a calculation monitor were supported, it could be assigned here:
                // workbook.Settings.CalculationOptions.CalculationMonitor = new MyCalculationMonitor();

                // Recalculate all formulas.
                try
                {
                    workbook.CalculateFormula();
                }
                catch (Exception calcEx)
                {
                    Console.WriteLine($"Error during formula calculation: {calcEx.Message}");
                    // Continue or exit as needed.
                }

                // Save the processed workbook.
                string outputPath = "output.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook processed and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}