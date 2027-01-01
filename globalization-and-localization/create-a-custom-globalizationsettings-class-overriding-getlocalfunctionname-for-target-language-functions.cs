// Title: How to create a custom GlobalizationSettings class in Aspose.Cells C# to localize Excel function names (e.g., map SUM to SOMME)
// Common Searches: Aspose.Cells C# custom GlobalizationSettings to translate Excel formulas to French | override GetLocalFunctionName for French function names in Aspose.Cells | map SUM to SOMME using Aspose.Cells SettableGlobalizationSettings | calculate workbook formulas with French localized function names in C# | save Excel file with localized formulas using Aspose.Cells C#
// Tags: Aspose.Cells SettableGlobalizationSettings C# | GetLocalFunctionName method override | French Excel function mapping | localized formula calculation | Xlsx workbook save with custom globalization

using System;
using Aspose.Cells;

namespace AsposeCellsCustomGlobalizationDemo
{
    // Custom globalization settings that maps standard English function names
    // to their localized equivalents (e.g., French).
    // The example defines a CustomGlobalizationSettings class that inherits SettableGlobalizationSettings and overrides GetLocalFunctionName to translate selected English Excel functions (SUM, AVERAGE, etc.) into French equivalents (SOMME, MOYENNE). The custom globalization is applied to a new Workbook, numeric data is added, a French formula (=SOMME) is entered, formulas are calculated, the result is printed, and the workbook is saved as an Xlsx file.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        // Override the method that returns the locale‑dependent function name
        // for a given standard (en‑US) function name.
        public override string GetLocalFunctionName(string standardName)
        {
            if (standardName == null)
                throw new ArgumentNullException(nameof(standardName));

            // Map a few common functions to French equivalents.
            // You can extend this switch with any functions you need.
            switch (standardName.ToUpperInvariant())
            {
                case "SUM":
                    return "SOMME";          // French for SUM
                case "AVERAGE":
                    return "MOYENNE";        // French for AVERAGE
                case "MAX":
                    return "MAX";            // Same in French, kept for illustration
                case "MIN":
                    return "MIN";            // Same in French, kept for illustration
                default:
                    // Fallback to the base implementation which returns the standard name
                    // if no custom mapping is defined.
                    return base.GetLocalFunctionName(standardName);
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Apply the custom globalization settings to the workbook.
                // -----------------------------------------------------------------
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // -----------------------------------------------------------------
                // 3. Populate some numeric data that will be summed.
                // -----------------------------------------------------------------
                for (int i = 1; i <= 5; i++)
                {
                    // Cells B1:B5 will contain the numbers 10, 20, 30, 40, 50
                    cells[$"B{i}"].PutValue(i * 10);
                }

                // -----------------------------------------------------------------
                // 4. Use the localized function name in a formula.
                //    Because we overrode GetLocalFunctionName, the engine will
                //    recognise "SOMME" as the French equivalent of "SUM".
                // -----------------------------------------------------------------
                cells["A1"].Formula = "=SOMME(B1:B5)";

                // -----------------------------------------------------------------
                // 5. Calculate all formulas in the workbook.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 6. Output the result to the console.
                // -----------------------------------------------------------------
                Console.WriteLine($"Result of localized function '=SOMME(B1:B5)' in A1: {cells["A1"].Value}");

                // -----------------------------------------------------------------
                // 7. Save the workbook so you can inspect it manually if desired.
                // -----------------------------------------------------------------
                const string outputPath = "CustomGlobalizationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
