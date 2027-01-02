using System;
using System.IO;
using Aspose.Cells;

namespace IterativeCalculationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "IterativeCalculationResult.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Set up a simple circular reference:
            // A1 = B1 + 1
            // B1 = A1 + 1
            cells["A1"].Formula = "=B1+1";
            cells["B1"].Formula = "=A1+1";

            // Enable iterative calculation if the properties exist (compatible with various Aspose.Cells versions)
            try
            {
                var settings = workbook.Settings;
                var iterationProp = settings.GetType().GetProperty("Iteration");
                if (iterationProp != null && iterationProp.CanWrite)
                {
                    iterationProp.SetValue(settings, true);
                }

                var maxIterProp = settings.GetType().GetProperty("MaxIteration");
                if (maxIterProp != null && maxIterProp.CanWrite)
                {
                    maxIterProp.SetValue(settings, 200);
                }

                var maxChangeProp = settings.GetType().GetProperty("MaxChange");
                if (maxChangeProp != null && maxChangeProp.CanWrite)
                {
                    maxChangeProp.SetValue(settings, 0.001);
                }

                var forceFullCalcProp = settings.GetType().GetProperty("ForceFullCalculate");
                if (forceFullCalcProp != null && forceFullCalcProp.CanWrite)
                {
                    forceFullCalcProp.SetValue(settings, true);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Warning: Unable to set iterative calculation settings. " + ex.Message);
            }

            // Perform calculation
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Calculation completed.");
                Console.WriteLine($"A1 = {cells["A1"].Value}");
                Console.WriteLine($"B1 = {cells["B1"].Value}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during calculation: " + ex.Message);
                return;
            }

            // Save the workbook (ensure the directory exists)
            try
            {
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}