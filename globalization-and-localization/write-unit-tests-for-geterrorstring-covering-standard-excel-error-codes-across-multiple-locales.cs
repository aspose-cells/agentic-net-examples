// Title: C# unit tests for Aspose.Cells GetErrorValueString with English, French, and German error code localization
// Common Searches: how to write unit tests for Aspose.Cells GetErrorValueString localization in C# | Aspose.Cells verify Excel error strings for French culture using unit test | C# test GetErrorValueString returns correct German error messages in Aspose.Cells | unit testing custom GlobalizationSettings error mapping in Aspose.Cells workbook | validate Excel error code translations with Aspose.Cells GetErrorValueString unit test
// Tags: Aspose.Cells GetErrorValueString culture test | C# Excel error localization Aspose.Cells | custom GlobalizationSettings error mapping unit test | multilingual Excel error code verification | unit test workbook globalization settings

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsErrorStringTests
{
    // Custom globalization settings that return localized error strings based on a culture identifier.
    // Provides C# unit tests that validate Aspose.Cells' GetErrorValueString method across English, French, and German locales using a custom GlobalizationSettings implementation. The tests assert correct localized error strings for all standard Excel error codes and confirm default behavior when no custom mapping is applied.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        private readonly string _culture;

        public CustomGlobalizationSettings(string culture)
        {
            _culture = culture?.ToLowerInvariant() ?? "en";
        }

        public override string GetErrorValueString(string err)
        {
            // Standard Excel error codes
            // err is expected to be like "#DIV/0!", "#N/A", etc.
            if (string.IsNullOrEmpty(err))
                return base.GetErrorValueString(err);

            // Map per culture
            var map = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase)
            {
                // English (default) – return the code itself
                ["en"] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "#DIV/0!", "#DIV/0!" },
                    { "#N/A", "#N/A" },
                    { "#NAME?", "#NAME?" },
                    { "#NULL!", "#NULL!" },
                    { "#NUM!", "#NUM!" },
                    { "#REF!", "#REF!" },
                    { "#VALUE!", "#VALUE!" }
                },
                // French
                ["fr"] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "#DIV/0!", "#DIV/0!" }, // French uses same symbol
                    { "#N/A", "#N/D" },
                    { "#NAME?", "#NOM?" },
                    { "#NULL!", "#VIDE!" },
                    { "#NUM!", "#NOMBRE!" },
                    { "#REF!", "#REF!" },
                    { "#VALUE!", "#VALEUR!" }
                },
                // German
                ["de"] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "#DIV/0!", "#DIV/0!" },
                    { "#N/A", "#NV" },
                    { "#NAME?", "#NAME?" }, // German often keeps the same token
                    { "#NULL!", "#NULL!" },
                    { "#NUM!", "#ZAHL!" },
                    { "#REF!", "#BEZUG!" },
                    { "#VALUE!", "#WERT!" }
                }
            };

            if (map.TryGetValue(_culture, out var cultureMap) && cultureMap.TryGetValue(err, out var localized))
            {
                return localized;
            }

            // Fallback to base implementation (which returns the original string)
            return base.GetErrorValueString(err);
        }
    }

    public static class ErrorStringUnitTests
    {
        // List of standard Excel error codes
        private static readonly string[] StandardErrors = new[]
        {
            "#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"
        };

        // Expected results per culture
        private static readonly Dictionary<string, Dictionary<string, string>> ExpectedResults = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase)
        {
            ["en"] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "#DIV/0!", "#DIV/0!" },
                { "#N/A", "#N/A" },
                { "#NAME?", "#NAME?" },
                { "#NULL!", "#NULL!" },
                { "#NUM!", "#NUM!" },
                { "#REF!", "#REF!" },
                { "#VALUE!", "#VALUE!" }
            },
            ["fr"] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "#DIV/0!", "#DIV/0!" },
                { "#N/A", "#N/D" },
                { "#NAME?", "#NOM?" },
                { "#NULL!", "#VIDE!" },
                { "#NUM!", "#NOMBRE!" },
                { "#REF!", "#REF!" },
                { "#VALUE!", "#VALEUR!" }
            },
            ["de"] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "#DIV/0!", "#DIV/0!" },
                { "#N/A", "#NV" },
                { "#NAME?", "#NAME?" },
                { "#NULL!", "#NULL!" },
                { "#NUM!", "#ZAHL!" },
                { "#REF!", "#BEZUG!" },
                { "#VALUE!", "#WERT!" }
            }
        };

        // Simple assertion helper
        private static void AssertEqual(string expected, string actual, string message)
        {
            if (!string.Equals(expected, actual, StringComparison.Ordinal))
            {
                throw new Exception($"Assertion Failed: {message}. Expected '{expected}', got '{actual}'.");
            }
        }

        // Runs tests for a specific culture
        public static void RunTestsForCulture(string culture)
        {
            Console.WriteLine($"Running GetErrorValueString tests for culture '{culture}'...");

            // Create a workbook and assign custom globalization settings
            Workbook wb = new Workbook();
            wb.Settings.GlobalizationSettings = new CustomGlobalizationSettings(culture);

            // Retrieve the settings instance to call the method directly
            var settings = wb.Settings.GlobalizationSettings as SettableGlobalizationSettings;
            if (settings == null)
                throw new Exception("Failed to cast GlobalizationSettings to SettableGlobalizationSettings.");

            foreach (var err in StandardErrors)
            {
                string expected = ExpectedResults[culture][err];
                string actual = settings.GetErrorValueString(err);
                AssertEqual(expected, actual, $"Error code '{err}' for culture '{culture}'");
                Console.WriteLine($"  {err} => '{actual}' (OK)");
            }

            Console.WriteLine($"All tests passed for culture '{culture}'.\n");
        }

        // Entry point for unit test execution
        public static void RunAll()
        {
            // Test default (English) behavior using the custom settings with "en"
            RunTestsForCulture("en");

            // Test French localization
            RunTestsForCulture("fr");

            // Test German localization
            RunTestsForCulture("de");

            // Additionally, verify that without custom settings the default implementation returns the original error string
            Console.WriteLine("Running default globalization settings test (no custom mapping)...");
            Workbook defaultWb = new Workbook(); // uses built‑in GlobalizationSettings
            var defaultSettings = defaultWb.Settings.GlobalizationSettings;
            foreach (var err in StandardErrors)
            {
                // The base GetErrorValueString simply returns the input string
                string result = defaultSettings.GetErrorValueString(err);
                AssertEqual(err, result, $"Default GetErrorValueString for '{err}'");
                Console.WriteLine($"  {err} => '{result}' (default OK)");
            }
            Console.WriteLine("Default globalization settings test passed.\n");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                ErrorStringUnitTests.RunAll();
                Console.WriteLine("All GetErrorValueString unit tests completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unit test failure: {ex.Message}");
                Environment.Exit(1);
            }
        }
    }
}
