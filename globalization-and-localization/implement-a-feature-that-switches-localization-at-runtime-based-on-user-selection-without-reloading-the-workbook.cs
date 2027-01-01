// Title: Switch Excel function language at runtime using Aspose.Cells SettableGlobalizationSettings in C#
// Common Searches: C# Aspose.Cells change workbook language based on user selection without reopening file | how to map SUM to localized name with SettableGlobalizationSettings in .NET | dynamic locale switching for Excel formulas using Aspose.Cells | apply user‑chosen locale to an existing workbook with Aspose.Cells C# example | set custom built‑in function names for Excel at runtime in Aspose.Cells
// Tags: runtime localization with SettableGlobalizationSettings | localize built‑in Excel functions C# | dynamic workbook language change Aspose.Cells | apply user selected locale without reload | custom function name mapping for formulas

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace LocalizationSwitchDemo
{
    // The sample loads or creates a workbook, asks the user for a language code, maps the standard SUM function to its localized name, creates a SettableGlobalizationSettings object, and injects it into the workbook via reflection to support multiple Aspose.Cells versions. It then writes a formula using the localized function name, recalculates the sheet, displays the result, and saves the file with a name that reflects the chosen locale—all without reloading the workbook.
    class Program
    {
        // Mapping of language codes to the localized name of the SUM function.
        private static readonly Dictionary<string, string> SumFunctionLocalization = new()
        {
            { "en", "SUM" },      // English
            { "de", "SUMME" },    // German
            { "fr", "SOMME" },    // French
            { "es", "SUMA" },     // Spanish
            { "pt", "SOMA" }      // Portuguese
        };

        static void Main(string[] args)
        {
            try
            {
                // Path to the source workbook. If it does not exist we create a simple workbook.
                const string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a simple workbook with some numeric data.
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Cells["A1"].PutValue(10);
                    sheet.Cells["A2"].PutValue(20);
                    sheet.Cells["A3"].PutValue(30);
                    Console.WriteLine($"Created a new workbook because \"{inputPath}\" was not found.");
                }

                // Prompt the user to select a locale.
                Console.WriteLine("Select a language for localization (enter the code):");
                foreach (var kvp in SumFunctionLocalization)
                {
                    Console.WriteLine($"  {kvp.Key} - {kvp.Value}");
                }
                Console.Write("Your choice: ");
                string locale = Console.ReadLine()?.Trim().ToLowerInvariant();

                if (string.IsNullOrEmpty(locale) || !SumFunctionLocalization.ContainsKey(locale))
                {
                    Console.WriteLine("Invalid or unsupported locale. Exiting.");
                    return;
                }

                // Prepare globalization settings for the selected locale.
                SettableGlobalizationSettings globalizationSettings = new SettableGlobalizationSettings();

                // Map the standard "SUM" function to its localized name.
                string localizedSumName = SumFunctionLocalization[locale];
                globalizationSettings.SetLocalBuiltInName("SUM", localizedSumName, true);

                // Apply the globalization settings to the workbook.
                // Use reflection to support different Aspose.Cells versions.
                var wbSettings = workbook.Settings;
                var prop = wbSettings.GetType().GetProperty("SetGlobalizationSettings");
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(wbSettings, globalizationSettings);
                }
                else
                {
                    var altProp = wbSettings.GetType().GetProperty("Setting");
                    if (altProp != null && altProp.CanWrite)
                    {
                        altProp.SetValue(wbSettings, globalizationSettings);
                    }
                    else
                    {
                        throw new InvalidOperationException("WorkbookSettings does not expose a writable globalization settings property.");
                    }
                }

                // Demonstrate the effect by writing a formula using the localized name.
                Worksheet activeSheet = workbook.Worksheets[0];
                string formula = $"={localizedSumName}(A1:A3)";
                activeSheet.Cells["B1"].Formula = formula;

                // Recalculate the workbook to evaluate the formula.
                workbook.CalculateFormula();

                // Output the result.
                Console.WriteLine($"Inserted formula \"{formula}\" into B1.");
                Console.WriteLine($"Calculated result in B1: {activeSheet.Cells["B1"].Value}");

                // Save the workbook with a name that reflects the chosen locale.
                string outputPath = $"output_{locale}.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved as \"{outputPath}\" with locale \"{locale}\" applied.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
