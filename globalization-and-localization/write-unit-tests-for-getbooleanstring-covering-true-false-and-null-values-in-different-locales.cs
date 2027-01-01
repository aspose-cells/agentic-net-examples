// Title: C# unit tests for Aspose.Cells GetBooleanValueString with true, false and null values across locales
// Common Searches: how to test GetBooleanValueString for true and false in Aspose.Cells C# | unit testing boolean string localization in Aspose.Cells workbook | Aspose.Cells GetBooleanValueString null argument handling test | verify custom globalization settings boolean strings in Aspose.Cells | C# example of testing GetBooleanValueString with Russian locale
// Tags: Aspose.Cells GetBooleanValueString unit test | custom globalization boolean strings Aspose.Cells | C# boolean localization testing | SettableGlobalizationSettings null value handling | Russian locale boolean string verification Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsBooleanStringTests
{
    // Simple assertion helper
    // The example defines a lightweight Assert helper and a CustomGlobalizationSettings class that overrides GetBooleanValueString. It runs four unit‑style tests: confirming the default workbook returns "TRUE"/"FALSE", checking custom English "Yes"/"No" strings, verifying custom Russian "ИСТИНА"/"ЛОЖЬ" strings, and ensuring that setting a null true‑value string falls back to the default while invoking GetBooleanValueString with a null argument via reflection throws an ArgumentException.
    internal static class Assert
    {
        public static void AreEqual(string expected, string actual, string testName)
        {
            if (!object.Equals(expected, actual))
            {
                throw new Exception($"{testName} FAILED. Expected: \"{expected ?? "null"}\", Actual: \"{actual ?? "null"}\"");
            }
            Console.WriteLine($"{testName} PASSED.");
        }

        public static void Throws<TException>(Action action, string testName) where TException : Exception
        {
            try
            {
                action();
                throw new Exception($"{testName} FAILED. Expected exception of type {typeof(TException).Name} was not thrown.");
            }
            catch (TException)
            {
                Console.WriteLine($"{testName} PASSED (exception thrown as expected).");
            }
        }
    }

    // Custom globalization settings to simulate different locales
    internal class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        private readonly string _trueString;
        private readonly string _falseString;

        public CustomGlobalizationSettings(string trueString, string falseString)
        {
            _trueString = trueString;
            _falseString = falseString;
        }

        public override string GetBooleanValueString(bool bv)
        {
            // Return the custom strings; if a stored string is null we simply return null.
            return bv ? _trueString : _falseString;
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // Run all tests
                TestDefaultBooleanStrings();
                TestCustomEnglishBooleanStrings();
                TestCustomRussianBooleanStrings();
                TestNullBooleanStringHandling();

                Console.WriteLine("All tests completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        // 1. Verify default globalization settings return "TRUE"/"FALSE"
        private static void TestDefaultBooleanStrings()
        {
            var wb = new Workbook(); // default workbook uses default GlobalizationSettings
            var settings = wb.Settings.GlobalizationSettings;

            string trueStr = settings.GetBooleanValueString(true);
            string falseStr = settings.GetBooleanValueString(false);

            Assert.AreEqual("TRUE", trueStr, nameof(TestDefaultBooleanStrings) + " - True");
            Assert.AreEqual("FALSE", falseStr, nameof(TestDefaultBooleanStrings) + " - False");
        }

        // 2. Verify custom English strings ("Yes"/"No")
        private static void TestCustomEnglishBooleanStrings()
        {
            var customSettings = new CustomGlobalizationSettings("Yes", "No");
            var wb = new Workbook();
            wb.Settings.GlobalizationSettings = customSettings;

            string trueStr = customSettings.GetBooleanValueString(true);
            string falseStr = customSettings.GetBooleanValueString(false);

            Assert.AreEqual("Yes", trueStr, nameof(TestCustomEnglishBooleanStrings) + " - True");
            Assert.AreEqual("No", falseStr, nameof(TestCustomEnglishBooleanStrings) + " - False");
        }

        // 3. Verify custom Russian strings ("ИСТИНА"/"ЛОЖЬ")
        private static void TestCustomRussianBooleanStrings()
        {
            var customSettings = new CustomGlobalizationSettings("ИСТИНА", "ЛОЖЬ");
            var wb = new Workbook();
            wb.Settings.GlobalizationSettings = customSettings;

            string trueStr = customSettings.GetBooleanValueString(true);
            string falseStr = customSettings.GetBooleanValueString(false);

            Assert.AreEqual("ИСТИНА", trueStr, nameof(TestCustomRussianBooleanStrings) + " - True");
            Assert.AreEqual("ЛОЖЬ", falseStr, nameof(TestCustomRussianBooleanStrings) + " - False");
        }

        // 4. Verify handling of null string values set via SetBooleanValueString
        private static void TestNullBooleanStringHandling()
        {
            // Create a SettableGlobalizationSettings instance and set a null string for true
            var settings = new SettableGlobalizationSettings();

            // Set null for the true value string (Aspose.Cells treats null as default)
            settings.SetBooleanValueString(true, null);
            settings.SetBooleanValueString(false, "No"); // keep false custom for comparison

            // GetBooleanValueString should now return the default "TRUE" for true
            string trueStr = settings.GetBooleanValueString(true);
            string falseStr = settings.GetBooleanValueString(false);

            Assert.AreEqual("TRUE", trueStr, nameof(TestNullBooleanStringHandling) + " - True (default after null)");
            Assert.AreEqual("No", falseStr, nameof(TestNullBooleanStringHandling) + " - False");

            // Ensure that passing a null argument via reflection throws an ArgumentException
            var methodInfo = typeof(SettableGlobalizationSettings).GetMethod("GetBooleanValueString");
            Assert.Throws<ArgumentException>(() => methodInfo.Invoke(settings, new object[] { null }), nameof(TestNullBooleanStringHandling) + " - Null argument via reflection");
        }
    }
}
