// Title: C# unit test for Aspose.Cells SettableGlobalizationSettings GetLocalFunctionName custom function localization
// Common Searches: how to write a unit test for GetLocalFunctionName using Aspose.Cells in C# | Aspose.Cells SettableGlobalizationSettings custom function name mapping example | verify localized Excel function names with GetLocalFunctionName in .NET | C# test for custom French function names (SUM, AVERAGE) in Aspose.Cells | unit testing Aspose.Cells globalization settings for function localization | using SetLocalFunctionName to localize Excel functions in a workbook C#
// Tags: Aspose.Cells SettableGlobalizationSettings function localization | GetLocalFunctionName unit test C# | custom Excel function name mapping Aspose.Cells | C# globalization settings verification Aspose.Cells | localized French Excel functions Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsLocalizationTests
{
    // Demonstrates how to create a Workbook, configure SettableGlobalizationSettings with custom local function names via SetLocalFunctionName, and assert that GetLocalFunctionName returns the expected localized names, including a sanity check for an unchanged function.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                RunGetLocalFunctionNameTests();
                Console.WriteLine("All tests passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }

        static void RunGetLocalFunctionNameTests()
        {
            // Create a new workbook (locale defaults to en-US)
            Workbook workbook = new Workbook();

            // Create custom globalization settings
            SettableGlobalizationSettings settings = new SettableGlobalizationSettings();

            // Define a set of standard function names and their expected localized equivalents
            var functionMappings = new (string Standard, string Local)[]
            {
                ("SUM", "SOMME"),          // French
                ("AVERAGE", "MOYENNE"),    // French
                ("MAX", "MAXIMUM"),        // Custom example
                ("MIN", "MINIMUM")         // Custom example
            };

            // Register the custom local names
            foreach (var mapping in functionMappings)
            {
                // The third parameter 'bidirectional' set to true allows reverse lookup as well
                settings.SetLocalFunctionName(mapping.Standard, mapping.Local, true);
            }

            // Apply the settings to the workbook
            workbook.Settings.GlobalizationSettings = settings;

            // Verify that GetLocalFunctionName returns the expected localized names
            foreach (var mapping in functionMappings)
            {
                string retrievedLocalName = settings.GetLocalFunctionName(mapping.Standard);
                AssertEqual(mapping.Local, retrievedLocalName,
                    $"GetLocalFunctionName returned unexpected value for standard function '{mapping.Standard}'.");
                Console.WriteLine($"Standard: {mapping.Standard} => Local: {retrievedLocalName}");
            }

            // Additional sanity check: a function that was not customized should return the original name
            string untouchedFunction = "COUNT";
            string resultForUntouched = settings.GetLocalFunctionName(untouchedFunction);
            AssertEqual(untouchedFunction, resultForUntouched,
                $"GetLocalFunctionName should return the original name for uncustomized function '{untouchedFunction}'.");
            Console.WriteLine($"Standard: {untouchedFunction} => Local (unchanged): {resultForUntouched}");
        }

        static void AssertEqual(string expected, string actual, string message)
        {
            if (!string.Equals(expected, actual, StringComparison.Ordinal))
            {
                throw new Exception($"{message} Expected: '{expected}', Actual: '{actual}'.");
            }
        }
    }
}
