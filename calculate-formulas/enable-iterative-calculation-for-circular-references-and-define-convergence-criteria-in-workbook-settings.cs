// Title: Enable iterative calculation and set convergence criteria for circular references in an Aspose.Cells workbook (C#)
// Common Searches: C# code to enable iterative calculation for circular references in Aspose.Cells | How to set MaxIteration and convergence tolerance in Aspose.Cells workbook | Aspose.Cells calculate formulas with iteration turned on using dynamic settings | Example of handling circular reference formulas in Aspose.Cells C# | Saving workbook after applying iterative calculation settings in Aspose.Cells
// Tags: iterative calculation Aspose.Cells C# | circular reference iteration Aspose.Cells | maxiteration setting Aspose.Cells workbook | convergence criteria Aspose.Cells formula engine | dynamic workbook settings C# | save workbook after iterative calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace IterativeCalculationDemo
{
    // The sample creates a new workbook, defines a circular reference between cells A1 and B1, enables iterative calculation by setting the Iteration flag and MaxIteration via a dynamic Settings object, runs formula calculation, outputs the resulting values, and saves the workbook as IterativeCalc.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Set up a simple circular reference:
                // A1 = B1
                // B1 = A1
                cells["A1"].Formula = "=B1";
                cells["B1"].Formula = "=A1";

                // Enable iterative calculation and define convergence criteria.
                // Use dynamic to avoid compile‑time dependency on specific Aspose.Cells versions.
                try
                {
                    dynamic settings = workbook.Settings;
                    settings.Iteration = true;          // Turn on iteration
                    settings.MaxIteration = 50;        // Maximum number of iterations
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Iterative settings could not be applied: " + ex.Message);
                }

                // Perform formula calculation
                workbook.CalculateFormula();

                // Output the results after iteration
                Console.WriteLine("After iterative calculation:");
                Console.WriteLine($"A1 = {cells["A1"].Value}");
                Console.WriteLine($"B1 = {cells["B1"].Value}");

                // Save the workbook to verify the settings persisted
                string outputPath = "IterativeCalc.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
