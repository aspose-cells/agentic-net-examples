using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomGlobalizationDemo
{
    // Custom globalization settings overriding boolean and error strings
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        // Override boolean display strings
        public override string GetBooleanValueString(bool value)
        {
            // Example: display in Russian
            return value ? "ИСТИНА" : "ЛОЖЬ";
        }

        // Override error value strings
        public override string GetErrorValueString(string errorCode)
        {
            // Map standard Excel error codes to custom text
            return errorCode switch
            {
                "#NAME?" => "#ИМЯ?",
                "#DIV/0!" => "#ДЕЛ/0!",
                "#REF!" => "#ССЫЛКА!",
                "#VALUE!" => "#ЗНАЧ!",
                "#N/A" => "#Н/Д",
                "#NUM!" => "#ЧИСЛО!",
                "#NULL!" => "#ПУСТО!",
                _ => base.GetErrorValueString(errorCode)
            };
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file to be loaded
            string inputFile = "sample.xlsx";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: The file '{inputFile}' was not found.");
                return;
            }

            try
            {
                // Load the workbook using the constructor (static Load method does not exist)
                Workbook workbook = new Workbook(inputFile);

                // Apply custom globalization settings to the workbook
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Demonstrate that the custom globalization settings are applied
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Write some test values
                cells["A1"].PutValue(true);
                cells["A2"].PutValue(false);
                cells["B1"].PutValue("#DIV/0!");
                cells["B2"].PutValue("#N/A");

                // Force calculation (not needed for literals but kept for completeness)
                workbook.CalculateFormula();

                // Output the string representations using the custom globalization
                Console.WriteLine("Custom Globalization Output:");
                Console.WriteLine($"A1 (Boolean true): {cells["A1"].StringValue}");
                Console.WriteLine($"A2 (Boolean false): {cells["A2"].StringValue}");
                Console.WriteLine($"B1 (Error DIV/0!): {cells["B1"].StringValue}");
                Console.WriteLine($"B2 (Error N/A): {cells["B2"].StringValue}");

                // Optionally save the workbook to verify that loading worked
                string outputFile = "loaded_with_custom_globalization.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully loaded and saved as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}