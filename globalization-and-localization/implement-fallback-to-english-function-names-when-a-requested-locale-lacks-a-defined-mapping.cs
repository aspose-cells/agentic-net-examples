// Title: Using Aspose.Cells GlobalizationSettings to fallback to English function names when a locale mapping is missing (C#)
// Common Searches: Aspose.Cells fallback to English function name when GetLocalFunctionName returns null in C# | C# example of custom SettableGlobalizationSettings with French function mapping and default to English | How to handle missing localized Excel formula names using Aspose.Cells GlobalizationSettings | Retrieve localized function name with fallback to original name in Aspose.Cells | Using a helper method to get local function name or fallback in Aspose.Cells formulas
// Tags: Aspose.Cells SettableGlobalizationSettings custom mapping | C# localized formula name retrieval | Excel function localization handling Aspose.Cells | GlobalizationSettings GetLocalFunctionName null safety | Workbook calculation with multilingual formulas C#

using System;
using Aspose.Cells;

namespace AsposeCellsFunctionFallbackDemo
{
    // The sample demonstrates how to create a helper method that obtains a localized Excel function name via Aspose.Cells GlobalizationSettings and automatically falls back to the original English name when the mapping is undefined or empty. It shows configuring SettableGlobalizationSettings with a French translation for the SUM function, applying these settings to a workbook, inserting sample data, setting formulas using the fallback helper for both mapped (SUM) and unmapped (AVERAGE) functions, calculating the results, and saving the workbook as FunctionFallbackDemo.xlsx.
    class Program
    {
        /// <param name="settings">The globalization settings applied to the workbook.</param>
        /// <param name="standardName">The English function name (e.g., "SUM").</param>
        /// <returns>Localized function name if defined; otherwise the original English name.</returns>
        private static string GetLocalFunctionNameOrFallback(GlobalizationSettings settings, string standardName)
        {
            // SettableGlobalizationSettings overrides GetLocalFunctionName, but other
            // GlobalizationSettings implementations may return null or empty when not defined.
            // Guard against null reference and empty strings.
            if (settings == null)
                throw new ArgumentNullException(nameof(settings));

            string localName = settings.GetLocalFunctionName(standardName);
            return string.IsNullOrEmpty(localName) ? standardName : localName;
        }

        static void Main(string[] args)
        {
            // Initialize a new workbook and obtain the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Create custom globalization settings with a French mapping.
            // ------------------------------------------------------------
            SettableGlobalizationSettings customSettings = new SettableGlobalizationSettings();

            // Map the English "SUM" function to the French "SOMME".
            // The third parameter (bidirectional) indicates that the reverse mapping
            // (French -> English) is also registered.
            customSettings.SetLocalFunctionName("SUM", "SOMME", true);

            // Apply the custom settings to the workbook.
            workbook.Settings.GlobalizationSettings = customSettings;

            // ------------------------------------------------------------
            // 2. Populate sample data in column B (B1:B5).
            // ------------------------------------------------------------
            double[] sampleValues = { 10, 20, 30, 40, 50 };
            for (int i = 0; i < sampleValues.Length; i++)
            {
                // Cells are zero‑based: row i, column 1 corresponds to B(i+1)
                worksheet.Cells[i, 1].PutValue(sampleValues[i]);
            }

            // ------------------------------------------------------------
            // 3. Set formulas using the helper that falls back to English.
            // ------------------------------------------------------------
            // Example 1: Function "SUM" has a French mapping ("SOMME").
            string sumFunc = GetLocalFunctionNameOrFallback(customSettings, "SUM");
            worksheet.Cells["A1"].Formula = $"={sumFunc}(B1:B5)";

            // Example 2: Function "AVERAGE" has no mapping; should fall back to "AVERAGE".
            string avgFunc = GetLocalFunctionNameOrFallback(customSettings, "AVERAGE");
            worksheet.Cells["A2"].Formula = $"={avgFunc}(B1:B5)";

            // ------------------------------------------------------------
            // 4. Calculate the formulas.
            // ------------------------------------------------------------
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during formula calculation: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 5. Output the results.
            // ------------------------------------------------------------
            Console.WriteLine("=== Function Localization Fallback Demo ===");
            Console.WriteLine($"Cell A1 formula: {worksheet.Cells["A1"].Formula}");
            Console.WriteLine($"Cell A1 value (should be sum of B1:B5): {worksheet.Cells["A1"].Value}");
            Console.WriteLine($"Cell A2 formula: {worksheet.Cells["A2"].Formula}");
            Console.WriteLine($"Cell A2 value (should be average of B1:B5): {worksheet.Cells["A2"].Value}");

            // ------------------------------------------------------------
            // 6. Save the workbook for visual verification (optional).
            // ------------------------------------------------------------
            string outputPath = "FunctionFallbackDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
