// Title: Enable iterative calculation, create a circular reference, and verify convergence tolerance with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable iterative calculation and set max iterations | Create circular reference in Excel workbook using Aspose.Cells C# | Aspose.Cells verify formula convergence tolerance after iterative calculation | Set iterative calculation settings via reflection in Aspose.Cells .NET | Check if circular reference formulas converge to zero with Aspose.Cells
// Tags: iterative calculation configuration Aspose.Cells | circular reference handling Aspose.Cells | convergence tolerance verification Aspose.Cells | reflection set MaxIteration Aspose.Cells | formula calculation with circular dependency Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new Workbook, enables iterative calculation via reflection, sets MaxIteration to 200, defines a circular reference (A1 = B1*0.5, B1 = A1*0.5), runs CalculateFormula, and validates that both cells converge to zero within a 1e-4 tolerance before saving the file as IterativeCalculation.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 1. Enable iterative calculation and define iteration settings
            // -----------------------------------------------------------------
            // Use reflection to set Iteration and MaxIteration (available in newer versions)
            var settings = workbook.Settings;
            var iterationProp = settings.GetType().GetProperty("Iteration");
            if (iterationProp != null && iterationProp.PropertyType == typeof(bool))
                iterationProp.SetValue(settings, true);

            var maxIterProp = settings.GetType().GetProperty("MaxIteration");
            if (maxIterProp != null && maxIterProp.PropertyType == typeof(int))
                maxIterProp.SetValue(settings, 200);

            // -----------------------------------------------------------------
            // 2. Create a circular reference
            // -----------------------------------------------------------------
            // Initialise cells with a starting value
            cells["A1"].PutValue(1.0); // starting value for A1
            cells["B1"].PutValue(1.0); // starting value for B1

            // Define formulas that reference each other
            // A1 = B1 * 0.5
            // B1 = A1 * 0.5
            cells["A1"].Formula = "=B1*0.5";
            cells["B1"].Formula = "=A1*0.5";

            // -----------------------------------------------------------------
            // 3. Calculate the workbook
            // -----------------------------------------------------------------
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 4. Verify convergence within a defined tolerance
            // -----------------------------------------------------------------
            double tolerance = 1e-4; // acceptable difference between successive values
            double a1Value = cells["A1"].DoubleValue;
            double b1Value = cells["B1"].DoubleValue;

            // Because the system converges to 0, we simply check that both values are close to 0
            bool a1Converged = Math.Abs(a1Value) < tolerance;
            bool b1Converged = Math.Abs(b1Value) < tolerance;

            Console.WriteLine($"A1 = {a1Value}");
            Console.WriteLine($"B1 = {b1Value}");
            Console.WriteLine($"Convergence check (tolerance = {tolerance}):");
            Console.WriteLine($"  A1 converged: {a1Converged}");
            Console.WriteLine($"  B1 converged: {b1Converged}");

            if (a1Converged && b1Converged)
                Console.WriteLine("Circular reference resolved successfully within the tolerance.");
            else
                Console.WriteLine("Circular reference did NOT converge within the tolerance.");

            // -----------------------------------------------------------------
            // 5. Save the workbook (optional, for visual verification)
            // -----------------------------------------------------------------
            string outputPath = "IterativeCalculation.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
