// Title: C# unit tests for Aspose.Cells GetErrorValueString covering standard Excel error codes in Russian and French locales
// Common Searches: how to write unit tests for GetErrorValueString with Russian localization in Aspose.Cells C# | Aspose.Cells C# verify French error string translation using SettableGlobalizationSettings | test fallback behavior for unknown Excel error codes in Aspose.Cells globalization settings | C# unit test standard Excel error tokens with default Aspose.Cells globalization | example of custom globalization settings for error strings in Aspose.Cells C#
// Tags: Aspose.Cells GetErrorValueString unit test | Russian Excel error string localization Aspose.Cells | French Excel error string localization Aspose.Cells | custom SettableGlobalizationSettings error mapping | unknown error fallback Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsErrorStringTests
{
    // Custom globalization settings for Russian locale
    // Provides C# unit tests that verify GetErrorValueString returns original Excel error tokens with default settings, correctly localized Russian and French tokens via custom SettableGlobalizationSettings, and falls back to the input string for unknown error codes.
    public class RussianGlobalizationSettings : SettableGlobalizationSettings
    {
        private static readonly Dictionary<string, string> RussianMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "#DIV/0!", "#ДЕЛ/0!" },
            { "#N/A",   "#Н/Д" },
            { "#NAME?", "#ИМЯ?" },
            { "#NULL!", "#ПУСТО!" },
            { "#NUM!",  "#ЧИСЛО!" },
            { "#REF!",  "#ССЫЛКА!" },
            { "#VALUE!","#ЗНАЧ!" }
        };

        public override string GetErrorValueString(string err)
        {
            if (RussianMap.TryGetValue(err, out var localized))
                return localized;
            return base.GetErrorValueString(err);
        }
    }

    // Custom globalization settings for French locale
    public class FrenchGlobalizationSettings : SettableGlobalizationSettings
    {
        private static readonly Dictionary<string, string> FrenchMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "#DIV/0!", "#DIV/0!" },   // French Excel keeps the same token
            { "#N/A",   "#N/D" },
            { "#NAME?", "#NOM?" },
            { "#NULL!", "#VIDE!" },
            { "#NUM!",  "#NOMBRE!" },
            { "#REF!",  "#REF!" },      // unchanged
            { "#VALUE!","#VALEUR!" }
        };

        public override string GetErrorValueString(string err)
        {
            if (FrenchMap.TryGetValue(err, out var localized))
                return localized;
            return base.GetErrorValueString(err);
        }
    }

    public static class GetErrorValueStringTests
    {
        private static readonly string[] StandardErrors = new[]
        {
            "#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"
        };

        public static void RunAll()
        {
            Console.WriteLine("Running GetErrorValueString tests...");

            RunTest(DefaultSettings_ReturnsOriginalErrorStrings);
            RunTest(RussianSettings_ReturnsLocalizedErrorStrings);
            RunTest(FrenchSettings_ReturnsLocalizedErrorStrings);
            RunTest(UnknownErrorString_FallsBackToBaseImplementation);

            Console.WriteLine("All tests completed.");
        }

        private static void RunTest(Action testMethod)
        {
            try
            {
                testMethod();
                Console.WriteLine($"{testMethod.Method.Name}: Passed");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"{testMethod.Method.Name}: Failed - {ex.Message}");
            }
        }

        private static void DefaultSettings_ReturnsOriginalErrorStrings()
        {
            // Arrange
            var settings = new SettableGlobalizationSettings();

            // Act & Assert
            foreach (var err in StandardErrors)
            {
                string result = settings.GetErrorValueString(err);
                if (result != err)
                    throw new Exception($"Expected '{err}' but got '{result}'.");
            }
        }

        private static void RussianSettings_ReturnsLocalizedErrorStrings()
        {
            // Arrange
            var wb = new Workbook();
            wb.Settings.GlobalizationSettings = new RussianGlobalizationSettings();
            var settings = (SettableGlobalizationSettings)wb.Settings.GlobalizationSettings;

            var expected = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "#DIV/0!", "#ДЕЛ/0!" },
                { "#N/A",   "#Н/Д" },
                { "#NAME?", "#ИМЯ?" },
                { "#NULL!", "#ПУСТО!" },
                { "#NUM!",  "#ЧИСЛО!" },
                { "#REF!",  "#ССЫЛКА!" },
                { "#VALUE!","#ЗНАЧ!" }
            };

            // Act & Assert
            foreach (var err in StandardErrors)
            {
                string result = settings.GetErrorValueString(err);
                if (!expected.TryGetValue(err, out var exp) || result != exp)
                    throw new Exception($"Russian translation mismatch for '{err}'. Expected '{exp}', got '{result}'.");
            }
        }

        private static void FrenchSettings_ReturnsLocalizedErrorStrings()
        {
            // Arrange
            var wb = new Workbook();
            wb.Settings.GlobalizationSettings = new FrenchGlobalizationSettings();
            var settings = (SettableGlobalizationSettings)wb.Settings.GlobalizationSettings;

            var expected = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "#DIV/0!", "#DIV/0!" },
                { "#N/A",   "#N/D" },
                { "#NAME?", "#NOM?" },
                { "#NULL!", "#VIDE!" },
                { "#NUM!",  "#NOMBRE!" },
                { "#REF!",  "#REF!" },
                { "#VALUE!","#VALEUR!" }
            };

            // Act & Assert
            foreach (var err in StandardErrors)
            {
                string result = settings.GetErrorValueString(err);
                if (!expected.TryGetValue(err, out var exp) || result != exp)
                    throw new Exception($"French translation mismatch for '{err}'. Expected '{exp}', got '{result}'.");
            }
        }

        private static void UnknownErrorString_FallsBackToBaseImplementation()
        {
            // Arrange
            var wb = new Workbook();
            wb.Settings.GlobalizationSettings = new RussianGlobalizationSettings();
            var settings = (SettableGlobalizationSettings)wb.Settings.GlobalizationSettings;
            string unknownError = "#UNKNOWN!";

            // Act
            string result = settings.GetErrorValueString(unknownError);

            // Assert
            if (result != unknownError)
                throw new Exception($"Expected unknown error to be unchanged, but got '{result}'.");
        }
    }

    public class Program
    {
        public static int Main(string[] args)
        {
            try
            {
                GetErrorValueStringTests.RunAll();
                return 0; // success
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                return 1; // failure
            }
        }
    }
}
