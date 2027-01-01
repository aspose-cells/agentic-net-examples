// Title: Override GetErrorValueString in a custom SettableGlobalizationSettings class to localize Excel error messages using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells custom globalization settings to translate Excel #DIV/0! error to Russian | How to provide localized error strings for Excel formulas with Aspose.Cells .NET | Implement GetErrorValueString override for Russian error messages in an Aspose.Cells workbook | Sample code for localizing Excel error codes using SettableGlobalizationSettings in C# | Aspose.Cells workbook localization of #N/A and #REF! errors in .NET
// Tags: custom SettableGlobalizationSettings error localization | Aspose.Cells GetErrorValueString override | Excel error code translation C# | localized Excel errors Aspose.Cells | Russian Excel error messages Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCustomErrorLocalization
{
    // Custom globalization settings that provide localized error strings.
    // The example defines a CustomGlobalizationSettings class that inherits from SettableGlobalizationSettings and overrides GetErrorValueString to return Russian equivalents for standard Excel error codes. The custom globalization is applied to a Workbook, formulas that generate various errors are evaluated, and the localized error strings are displayed and saved to an XLSX file.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        // Override the method that returns the display string for an error value.
        public override string GetErrorValueString(string err)
        {
            // The incoming error string is one of the standard Excel error codes,
            // e.g. "#DIV/0!", "#NAME?", "#REF!", "#VALUE!", "#N/A", "#NUM!", "#NULL!".
            // Return a localized version (example uses Russian translations).
            switch (err)
            {
                case "#DIV/0!": return "#ДЕЛ/0!";
                case "#NAME?": return "#ИМЯ?";
                case "#REF!":  return "#ССЫЛКА!";
                case "#VALUE!": return "#ЗНАЧ!";
                case "#N/A":   return "#Н/Д";
                case "#NUM!":  return "#ЧИСЛО!";
                case "#NULL!": return "#ПУСТО!";
                default:       return base.GetErrorValueString(err);
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Apply the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Populate cells with values that will generate different error types.
                cells["A1"].PutValue(10);          // Normal numeric value.
                cells["B1"].PutValue(0);           // Zero, will cause division by zero.
                cells["C1"].Formula = "=A1/B1";    // #DIV/0! error.
                cells["D1"].Formula = "=UNKNOWNFUNC()"; // #NAME? error.
                cells["E1"].Formula = "=A1+\"text\"";   // #VALUE! error.
                cells["F1"].Formula = "=A1/0";          // Another #DIV/0! error.
                cells["G1"].Formula = "=A1/\"\"";       // #VALUE! error.
                cells["H1"].Formula = "=A1+INDIRECT(\"Z100\")"; // #REF! error.
                cells["I1"].Formula = "=NA()";          // #N/A error.
                cells["J1"].Formula = "=SQRT(-1)";      // #NUM! error.
                cells["K1"].Formula = "=A1*B1";         // Valid formula (no error).

                // Calculate all formulas so that error values are generated.
                workbook.CalculateFormula();

                // Display the string representation of each cell, which will use the localized error strings.
                Console.WriteLine("Cell values after calculation (localized error strings):");
                for (int col = 0; col < 11; col++)
                {
                    string cellName = CellsHelper.CellIndexToName(0, col);
                    string display = cells[0, col].StringValue;
                    Console.WriteLine($"{cellName}: {display}");
                }

                // Save the workbook to verify the visual representation.
                string outputPath = "LocalizedErrorsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
