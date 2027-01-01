// Title: C# – Override GetBooleanValueString in Aspose.Cells to display locale‑specific TRUE/FALSE strings
// Common Searches: how to display true false values in French using Aspose.Cells C# | override GetBooleanValueString to customize boolean text for different cultures in Excel | example of custom globalization settings for boolean localization in Aspose.Cells workbook | C# code to change true/false representation based on locale when saving XLSX with Aspose.Cells | Aspose.Cells boolean string localization per culture .NET tutorial
// Tags: custom boolean globalization Aspose.Cells | locale specific true false strings Excel C# | culture based boolean representation workbook | Aspose.Cells workbook culture customization | boolean value localization .NET Excel

using System;
using System.Collections.Generic;
using System.Globalization;
using Aspose.Cells;

namespace AsposeCellsBooleanLocalizationDemo
{
    // Custom globalization settings that returns locale‑specific strings for boolean values.
    // The sample defines a CustomBooleanGlobalizationSettings class that inherits from GlobalizationSettings and overrides GetBooleanValueString to return TRUE/FALSE strings according to a supplied culture (e.g., fr-FR, de-DE). The custom globalization is applied to a Workbook, boolean values are written to cells, their localized string representations are displayed, and the workbook is saved as an XLSX file.
    public class CustomBooleanGlobalizationSettings : GlobalizationSettings
    {
        private readonly string _cultureName;
        private static readonly Dictionary<string, (string TrueString, string FalseString)> _boolStrings
            = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase)
        {
            { "en-US", ("TRUE", "FALSE") },
            { "fr-FR", ("VRAI", "FAUX") },
            { "de-DE", ("WAHR", "FALSCH") },
            { "es-ES", ("VERDADERO", "FALSO") },
            { "ru-RU", ("ИСТИНА", "ЛОЖЬ") },
            // Add more locales as needed
        };

        public CustomBooleanGlobalizationSettings(string cultureName)
        {
            _cultureName = cultureName ?? CultureInfo.CurrentCulture.Name;
        }

        public override string GetBooleanValueString(bool bv)
        {
            if (_boolStrings.TryGetValue(_cultureName, out var pair))
            {
                return bv ? pair.TrueString : pair.FalseString;
            }

            // Fallback to invariant (English) if locale not defined
            return bv ? "TRUE" : "FALSE";
        }

        // Optionally, you can also override other methods (e.g., GetErrorValueString) if needed.
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Determine the locale to use. You can change this value or obtain it from user input.
            string locale = "fr-FR"; // Example: French (France)

            Console.WriteLine($"Applying custom boolean strings for locale: {locale}");

            // Create a new workbook and obtain the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Apply the custom globalization settings to the workbook.
            workbook.Settings.GlobalizationSettings = new CustomBooleanGlobalizationSettings(locale);

            // Insert boolean values into cells.
            sheet.Cells["A1"].PutValue(true);
            sheet.Cells["A2"].PutValue(false);

            // Retrieve and display the string representations as they will appear in the file.
            string a1String = sheet.Cells["A1"].StringValue;
            string a2String = sheet.Cells["A2"].StringValue;

            Console.WriteLine($"Cell A1 (true) displays as: {a1String}");
            Console.WriteLine($"Cell A2 (false) displays as: {a2String}");

            // Save the workbook to verify the result.
            string outputPath = "CustomBooleanLocalizationDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
