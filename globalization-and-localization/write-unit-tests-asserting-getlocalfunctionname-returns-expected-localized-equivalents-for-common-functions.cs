// Title: C# unit test for Aspose.Cells GetLocalFunctionName with French function name mapping using SettableGlobalizationSettings
// Common Searches: how to test GetLocalFunctionName for French translations in Aspose.Cells C# | unit testing custom function name localization with Aspose.Cells SettableGlobalizationSettings | verify that SUM maps to SOMME using Aspose.Cells globalization API | C# example for asserting localized Excel function names in Aspose.Cells | Aspose.Cells GetLocalFunctionName returns original name for unknown functions test
// Tags: Aspose.Cells GetLocalFunctionName unit testing | SettableGlobalizationSettings French function mapping | Excel function localization C# | custom globalization settings Aspose.Cells | verify localized function names Aspose.Cells | unknown function fallback GetLocalFunctionName

using System;
using System.Collections.Generic;
using System.Diagnostics;
using Aspose.Cells;

namespace AsposeCellsLocalizationTests
{
    // The sample creates a Workbook, configures SettableGlobalizationSettings with French translations for standard Excel functions (SUM, AVERAGE, MAX, MIN) via SetLocalFunctionName, and then runs C# unit‑test style assertions that GetLocalFunctionName returns the expected localized names. It also checks that an unmapped function name is returned unchanged, logs pass/fail results, and sets the process exit code based on the outcome.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (no need to load any file)
            Workbook workbook = new Workbook();

            // Create custom globalization settings
            SettableGlobalizationSettings settings = new SettableGlobalizationSettings();

            // Define a set of standard function names and their expected localized equivalents
            // For demonstration we use French equivalents
            var functionMappings = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "SUM", "SOMME" },
                { "AVERAGE", "MOYENNE" },
                { "MAX", "MAX" },      // French uses the same word for MAX
                { "MIN", "MIN" }       // French uses the same word for MIN
            };

            // Register the custom local function names (bidirectional = true)
            foreach (var kvp in functionMappings)
            {
                settings.SetLocalFunctionName(kvp.Key, kvp.Value, true);
            }

            // Apply the settings to the workbook
            workbook.Settings.GlobalizationSettings = settings;

            // Run the assertions
            Console.WriteLine("Running GetLocalFunctionName unit tests...");
            int passed = 0;
            int failed = 0;

            foreach (var kvp in functionMappings)
            {
                string standardName = kvp.Key;
                string expectedLocal = kvp.Value;

                try
                {
                    string actualLocal = settings.GetLocalFunctionName(standardName);

                    if (string.Equals(actualLocal, expectedLocal, StringComparison.Ordinal))
                    {
                        Console.WriteLine($"[PASS] {standardName} => {actualLocal}");
                        passed++;
                    }
                    else
                    {
                        Console.WriteLine($"[FAIL] {standardName} => Expected: {expectedLocal}, Got: {actualLocal}");
                        failed++;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[ERROR] Exception while testing {standardName}: {ex.Message}");
                    failed++;
                }
            }

            // Additional sanity check: unknown function should return the input unchanged
            string unknownStandard = "UNKNOWNFUNC";
            string unknownResult = settings.GetLocalFunctionName(unknownStandard);
            if (unknownResult == unknownStandard)
            {
                Console.WriteLine($"[PASS] Unknown function returns unchanged value: {unknownResult}");
                passed++;
            }
            else
            {
                Console.WriteLine($"[FAIL] Unknown function expected to return '{unknownStandard}' but got '{unknownResult}'");
                failed++;
            }

            Console.WriteLine();
            Console.WriteLine($"Test Summary: Passed = {passed}, Failed = {failed}");

            // Exit code reflects test outcome (0 = all passed)
            Environment.ExitCode = failed == 0 ? 0 : 1;
        }
    }
}
