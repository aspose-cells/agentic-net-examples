// Title: How to configure iterative calculation (enable iteration, set max iterations and precision) for circular references using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# enable iterative calculation and set maximum iterations for circular references | Set precision tolerance with PrecisionAsDisplayed in an Aspose.Cells workbook using C# | Use reflection to configure iterative calculation properties in Aspose.Cells .NET | Calculate circular reference formulas with custom iteration limits in Aspose.Cells | Force full recalculation on each workbook calculation in Aspose.Cells C#
// Tags: iterative calculation settings Aspose.Cells C# | max iteration property Aspose.Cells workbook | precision as displayed option Aspose.Cells | circular reference handling Aspose.Cells | force full calculate Aspose.Cells

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

// The example creates an in‑memory Workbook, uses reflection to enable iterative calculation and set MaxIteration, PrecisionAsDisplayed, and ForceFullCalculate, builds a simple circular reference between A1 and B1, triggers formula calculation, outputs the results, and saves the workbook as an .xlsx file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook (in‑memory, no input file required)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // -----------------------------------------------------------------
            // 2. Configure iterative calculation settings (using reflection to
            //    stay compatible with different Aspose.Cells versions)
            // -----------------------------------------------------------------
            WorkbookSettings settings = workbook.Settings;
            Type settingsType = settings.GetType();

            // Helper to set a property if it exists
            void SetIfExists(string name, object value)
            {
                PropertyInfo prop = settingsType.GetProperty(name, BindingFlags.Public | BindingFlags.Instance);
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(settings, value);
                }
            }

            SetIfExists("Iteration", true);                 // enable iterative calculation
            SetIfExists("MaxIteration", 200);               // increase max iterations
            SetIfExists("PrecisionAsDisplayed", true);      // use precision as displayed
            SetIfExists("ForceFullCalculate", true);        // force full recalculation each time

            // -----------------------------------------------------------------
            // 3. Build a simple circular reference scenario
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "CircularDemo";

            // Cell A1 depends on B1, and B1 depends on A1 – a classic circular reference
            sheet.Cells["A1"].Formula = "=B1+1";
            sheet.Cells["B1"].Formula = "=A1+1";

            // -----------------------------------------------------------------
            // 4. Trigger calculation
            // -----------------------------------------------------------------
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 5. Output the results to the console
            // -----------------------------------------------------------------
            Console.WriteLine("After iterative calculation:");
            Console.WriteLine($"A1 = {sheet.Cells["A1"].Value}");
            Console.WriteLine($"B1 = {sheet.Cells["B1"].Value}");

            // -----------------------------------------------------------------
            // 6. Save the workbook to verify the settings are persisted
            // -----------------------------------------------------------------
            string outputPath = "IterativeCalculationDemo.xlsx";

            // Ensure the directory exists (prevent FileNotFoundException on save)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Any unexpected errors are reported here
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
