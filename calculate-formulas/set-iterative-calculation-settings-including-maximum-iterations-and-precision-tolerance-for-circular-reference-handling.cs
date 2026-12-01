// Title: Configure iterative calculation with maximum iterations and precision-as-displayed for circular references using Aspose.Cells in C#
// Common Searches: how to set max iteration count for iterative calculation in Aspose.Cells C# | enable precision-as-displayed when handling circular references with Aspose.Cells | use reflection to configure iterative calculation settings across different Aspose.Cells versions | Aspose.Cells example for circular reference A1 B1 with iterative formula evaluation | C# code to turn on iterative calculation and define tolerance in Aspose.Cells workbook
// Tags: iterative calculation settings Aspose.Cells | max iteration property Aspose.Cells workbook | precision as displayed Aspose.Cells | circular reference handling Aspose.Cells | reflection based configuration Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace IterativeCalculationDemo
{
    // The sample creates a workbook, defines a circular reference between cells A1 and B1, and uses reflection to enable iterative calculation, set the maximum iteration count to 200, and activate precision-as-displayed. It then calculates the formulas, outputs the results, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Set up a simple circular reference:
            // A1 = B1 + 1
            // B1 = A1 + 1
            sheet.Cells["A1"].Formula = "=B1+1";
            sheet.Cells["B1"].Formula = "=A1+1";

            // Configure iterative calculation settings using reflection
            // to stay compatible with different Aspose.Cells versions.
            try
            {
                var settings = workbook.Settings;
                var type = settings.GetType();

                var iterationProp = type.GetProperty("Iteration");
                if (iterationProp != null && iterationProp.CanWrite)
                {
                    iterationProp.SetValue(settings, true);
                }

                var maxIterProp = type.GetProperty("MaxIteration");
                if (maxIterProp != null && maxIterProp.CanWrite)
                {
                    maxIterProp.SetValue(settings, 200);
                }

                var precisionProp = type.GetProperty("PrecisionAsDisplayed");
                if (precisionProp != null && precisionProp.CanWrite)
                {
                    precisionProp.SetValue(settings, true);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error configuring iterative settings: " + ex.Message);
            }

            // Perform calculation and display results
            try
            {
                workbook.CalculateFormula();

                double a1Value = sheet.Cells["A1"].DoubleValue;
                double b1Value = sheet.Cells["B1"].DoubleValue;

                Console.WriteLine("After iterative calculation:");
                Console.WriteLine($"A1 = {a1Value}");
                Console.WriteLine($"B1 = {b1Value}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during calculation: " + ex.Message);
            }

            // Save the workbook to verify the settings are persisted
            string outputPath = "IterativeCalculationDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}
