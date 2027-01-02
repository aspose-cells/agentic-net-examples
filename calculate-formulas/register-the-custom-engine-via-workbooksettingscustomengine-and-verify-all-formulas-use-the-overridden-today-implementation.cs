using System;
using System.IO;
using Aspose.Cells;

namespace Aspose.Cells
{
    // Define ICustomEngine if it is not present in the referenced Aspose.Cells version.
    // This matches the expected interface used by WorkbookSettings.CustomEngine.
    public interface ICustomEngine
    {
        /// <summary>
        /// Called by Aspose.Cells to calculate a custom function.
        /// </summary>
        /// <param name="functionName">Name of the function being evaluated.</param>
        /// <param name="args">Arguments passed to the function.</param>
        /// <returns>Result of the custom function or null to let the default engine handle it.</returns>
        object CalculateCustomFunction(string functionName, object[] args);

        /// <summary>
        /// Friendly name of the custom engine (used for diagnostics).
        /// </summary>
        string Name { get; }
    }
}

namespace CustomEngineDemo
{
    // Custom engine that overrides the TODAY function to always return a fixed date.
    public class FixedTodayEngine : ICustomEngine
    {
        // Fixed date that will be returned for TODAY().
        private static readonly DateTime FixedDate = new DateTime(2000, 1, 1);

        // This method is called by Aspose.Cells for any custom function.
        // Return a value for the function name you want to override, otherwise return null.
        public object CalculateCustomFunction(string functionName, object[] args)
        {
            // Intercept the TODAY function (case‑insensitive).
            if (string.Equals(functionName, "TODAY", StringComparison.OrdinalIgnoreCase))
            {
                // Aspose.Cells expects a DateTime for TODAY.
                // Returning a DateTime will be automatically converted to the Excel serial number.
                return FixedDate;
            }

            // For all other functions let the default engine handle them.
            return null;
        }

        // Friendly name for diagnostics.
        public string Name => "FixedTodayEngine";
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and place some formulas that use TODAY().
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Simple TODAY()
                sheet.Cells["A1"].Formula = "=TODAY()";

                // TODAY() plus 5 days
                sheet.Cells["A2"].Formula = "=TODAY()+5";

                // TODAY() multiplied by 2 (Excel treats dates as numbers)
                sheet.Cells["A3"].Formula = "=TODAY()*2";

                // -----------------------------------------------------------------
                // 2. Register the custom engine (using reflection to stay compatible with
                //    different Aspose.Cells versions).
                // -----------------------------------------------------------------
                try
                {
                    var settings = workbook.Settings;
                    var prop = settings.GetType().GetProperty("CustomEngine");
                    if (prop != null && prop.CanWrite)
                    {
                        prop.SetValue(settings, new FixedTodayEngine());
                    }
                    else
                    {
                        Console.WriteLine("CustomEngine property is not available in this Aspose.Cells version.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to set custom engine: {ex.Message}");
                }

                // -----------------------------------------------------------------
                // 3. Recalculate all formulas so that the custom TODAY implementation is used.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 4. Verify that the formulas have been evaluated using the overridden TODAY.
                // -----------------------------------------------------------------
                Console.WriteLine("=== Formula Evaluation Results ===");
                Console.WriteLine($"A1 (TODAY())          : {sheet.Cells["A1"].StringValue}");
                Console.WriteLine($"A2 (TODAY()+5)        : {sheet.Cells["A2"].StringValue}");
                Console.WriteLine($"A3 (TODAY()*2)        : {sheet.Cells["A3"].StringValue}");

                // Expected values based on the fixed date (2000‑01‑01).
                DateTime expectedToday = new DateTime(2000, 1, 1);
                double expectedSerial = expectedToday.ToOADate(); // Excel serial for 2000‑01‑01
                double expectedSerialTimes2 = expectedSerial * 2;

                bool a1Ok = Math.Abs(sheet.Cells["A1"].DoubleValue - expectedSerial) < 1e-6;
                bool a2Ok = Math.Abs(sheet.Cells["A2"].DoubleValue - (expectedSerial + 5)) < 1e-6;
                bool a3Ok = Math.Abs(sheet.Cells["A3"].DoubleValue - expectedSerialTimes2) < 1e-6;

                Console.WriteLine();
                Console.WriteLine("=== Verification ===");
                Console.WriteLine($"A1 correct? {a1Ok}");
                Console.WriteLine($"A2 correct? {a2Ok}");
                Console.WriteLine($"A3 correct? {a3Ok}");

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional – demonstrates that the saved file
                //    also contains the evaluated values).
                // -----------------------------------------------------------------
                string outPath = "CustomEngineDemo.xlsx";

                // Ensure the directory exists before saving.
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outPath));
                if (!Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outPath);
                Console.WriteLine();
                Console.WriteLine($"Workbook saved to \"{outPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}