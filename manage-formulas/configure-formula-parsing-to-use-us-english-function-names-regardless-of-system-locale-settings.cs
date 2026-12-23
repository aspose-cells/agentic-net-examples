using System;
using System.Globalization;
using Aspose.Cells;

namespace AsposeCellsFormulaLocalizationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // Simulate a non‑US locale (e.g., French) to prove that the
                // workbook will still use US English function names.
                // ------------------------------------------------------------
                CultureInfo originalCulture = CultureInfo.CurrentCulture;
                CultureInfo.CurrentCulture = new CultureInfo("fr-FR");
                Console.WriteLine($"Current .NET culture set to: {CultureInfo.CurrentCulture.Name}");

                // ------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 2. Populate some numeric data that will be summed.
                // ------------------------------------------------------------
                for (int i = 0; i < 5; i++)
                {
                    cells[i, 1].PutValue(i + 1); // B1..B5 = 1,2,3,4,5
                }

                // ------------------------------------------------------------
                // 3. Configure globalization settings to force US English
                //    function names regardless of the system locale.
                // ------------------------------------------------------------
                SettableGlobalizationSettings usSettings = new SettableGlobalizationSettings();

                // Map the standard (en‑US) function names to themselves.
                // The third parameter (replaceExisting) is true to ensure any
                // locale‑specific mapping is overridden.
                usSettings.SetLocalFunctionName("SUM", "SUM", true);
                usSettings.SetLocalFunctionName("AVERAGE", "AVERAGE", true);
                usSettings.SetLocalFunctionName("IF", "IF", true);
                usSettings.SetLocalFunctionName("MAX", "MAX", true);
                usSettings.SetLocalFunctionName("MIN", "MIN", true);
                // Add more functions as needed...

                // Apply the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = usSettings;

                // ------------------------------------------------------------
                // 4. Write a formula using US English function names.
                // ------------------------------------------------------------
                cells[0, 0].Formula = "=SUM(B1:B5)"; // A1 = SUM of B1:B5
                cells[0, 0].PutValue(cells[0, 0].Formula); // optional: just to show the formula string

                // ------------------------------------------------------------
                // 5. Calculate the workbook formulas.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 6. Output the result to the console.
                // ------------------------------------------------------------
                Console.WriteLine($"Formula in A1: {cells[0, 0].Formula}");
                Console.WriteLine($"Calculated value in A1: {cells[0, 0].Value}");

                // ------------------------------------------------------------
                // 7. Save the workbook to verify the result visually.
                // ------------------------------------------------------------
                string outputPath = "USFormulaDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // ------------------------------------------------------------
                // Restore original culture (good practice for library code).
                // ------------------------------------------------------------
                CultureInfo.CurrentCulture = originalCulture;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}