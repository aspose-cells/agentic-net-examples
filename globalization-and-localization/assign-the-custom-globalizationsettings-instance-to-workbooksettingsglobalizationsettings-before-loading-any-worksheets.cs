// Title: How to assign a custom GlobalizationSettings object to Workbook.Settings before loading worksheets in Aspose.Cells for .NET
// Common Searches: Aspose.Cells set custom GlobalizationSettings before opening workbook C# | override Excel boolean and error strings with Aspose.Cells .NET | apply Russian localization to cell values using Aspose.Cells GlobalizationSettings | assign workbook.Settings.GlobalizationSettings in C# example | save workbook after customizing GlobalizationSettings in Aspose.Cells
// Tags: assign custom GlobalizationSettings to workbook Aspose.Cells | override boolean and error string representations Excel .NET | apply Russian locale to cell values Aspose.Cells | set workbook globalization settings prior to worksheet load | preserve custom globalization on workbook save Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsGlobalizationDemo
{
    // Custom globalization settings that override boolean and error string representations
    // The example loads an Excel file with Aspose.Cells, creates a subclass of GlobalizationSettings that provides Russian equivalents for boolean and error values, assigns this instance to workbook.Settings.GlobalizationSettings before any worksheet is accessed, reads cell StringValue to show the localized strings, and saves the workbook while retaining the custom globalization settings.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        // Override boolean display strings (e.g., Russian equivalents)
        public override string GetBooleanValueString(bool value)
        {
            return value ? "ИСТИНА" : "ЛОЖЬ";
        }

        // Override error value display strings
        public override string GetErrorValueString(string err)
        {
            return err switch
            {
                "#NAME?" => "#ИМЯ?",
                "#DIV/0!" => "#ДЕЛ/0!",
                "#REF!" => "#ССЫЛКА!",
                "#VALUE!" => "#ЗНАЧ?",
                "#N/A" => "#Н/Д",
                "#NUM!" => "#ЧИСЛО!",
                "#NULL!" => "#ПУСТО!",
                _ => base.GetErrorValueString(err)
            };
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";

            // Verify that the input file exists before proceeding.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from file.
                Workbook workbook = new Workbook(inputPath);

                // Assign the custom globalization settings before accessing any worksheets.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Demonstrate the effect of the custom globalization settings.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                Console.WriteLine("=== Cell Values After Applying Custom Globalization Settings ===");
                int maxRow = Math.Min(5, cells.MaxDataRow + 1);
                int maxCol = Math.Min(5, cells.MaxDataColumn + 1);

                for (int row = 0; row < maxRow; row++)
                {
                    for (int col = 0; col < maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        // Use StringValue to get the displayed string according to globalization settings.
                        Console.Write($"{cell.StringValue}\t");
                    }
                    Console.WriteLine();
                }

                // Optionally, save the workbook to verify that the settings persist when reopened.
                const string outputPath = "output_custom_globalization.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with custom globalization settings applied.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
