// Title: C# console application that prompts for a target language and localizes an Excel workbook using Aspose.Cells
// Common Searches: how to prompt user for a culture code and apply workbook localization with Aspose.Cells in C# | set workbook language property and culture for formula evaluation in a C# console app using Aspose.Cells | C# example for applying culture‑specific date and number formats to an .xlsx file with Aspose.Cells | save a localized Excel file with the culture code in the filename using Aspose.Cells C# | load or create a workbook and change the built‑in Language document property via Aspose.Cells
// Tags: aspose.cells apply workbook cultureinfo | aspose.cells set built-in language property | aspose.cells culture-specific number formatting | aspose.cells console language selection | aspose.cells save workbook with culture code filename

using System;
using System.Collections.Generic;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace WorkbookLocalizationDemo
{
    // The sample defines a dictionary of supported cultures, prompts the user to choose one, loads an existing 'input.xlsx' or creates a new workbook, sets the built‑in Language document property and the workbook's Settings.CultureInfo to the selected culture, writes a date and a number using culture‑aware styles, and saves the localized workbook as 'output_<culture>.xlsx' with Aspose.Cells.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Define supported languages
                var languages = GetSupportedLanguages();

                // 2. Prompt user to select a language
                Console.WriteLine("Select a target language for workbook localization:");
                int index = 1;
                foreach (var kvp in languages)
                {
                    Console.WriteLine($"{index}. {kvp.Key} ({kvp.Value})");
                    index++;
                }

                Console.Write("Enter the number of your choice: ");
                string input = Console.ReadLine();
                if (!int.TryParse(input, out int choice) || choice < 1 || choice > languages.Count)
                {
                    Console.WriteLine("Invalid selection. Exiting.");
                    return;
                }

                // 3. Resolve the selected culture code
                var selectedCultureCode = GetCultureCodeByIndex(languages, choice);
                Console.WriteLine($"You selected: {selectedCultureCode}");

                // 4. Load or create a workbook
                string sourcePath = "input.xlsx";
                Workbook workbook;
                if (System.IO.File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from '{sourcePath}'.");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Data";
                    sheet.Cells["A1"].PutValue("Sample Text");
                    sheet.Cells["B1"].PutValue(12345);
                    Console.WriteLine("Created a new workbook with sample data.");
                }

                // 5. Apply localization
                ApplyLocalization(workbook, selectedCultureCode);

                // 6. Save the localized workbook
                string outputPath = $"output_{selectedCultureCode}.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static Dictionary<string, string> GetSupportedLanguages()
        {
            return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "English (United States)", "en-US" },
                { "French (France)", "fr-FR" },
                { "German (Germany)", "de-DE" },
                { "Spanish (Spain)", "es-ES" },
                { "Japanese (Japan)", "ja-JP" },
                { "Chinese (Simplified, China)", "zh-CN" }
            };
        }

        /// <summary>
        /// Retrieves the culture code based on the user's numeric selection.
        /// </summary>
        private static string GetCultureCodeByIndex(Dictionary<string, string> languages, int index)
        {
            int i = 1;
            foreach (var kvp in languages)
            {
                if (i == index)
                    return kvp.Value;
                i++;
            }
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        /// <summary>
        /// Applies localization settings to the workbook:
        ///   * Sets the built‑in document property "Language".
        ///   * Sets the workbook's culture for formula evaluation and formatting.
        ///   * Demonstrates a localized date and number format in the first worksheet.
        /// </summary>
        private static void ApplyLocalization(Workbook workbook, string cultureCode)
        {
            // Set built‑in document property
            BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;
            builtInProps.Language = cultureCode;

            // Set workbook culture (affects formulas, number/date formatting, etc.)
            CultureInfo ci = new CultureInfo(cultureCode);
            workbook.Settings.CultureInfo = ci;

            // Write a localized date and number to show the effect
            Worksheet ws = workbook.Worksheets[0];
            ws.Cells["A2"].PutValue(DateTime.Now);
            ws.Cells["B2"].PutValue(12345.6789);

            // Apply style that uses the workbook's culture
            Style style = workbook.CreateStyle();
            style.Number = 14; // General date format
            ws.Cells["A2"].SetStyle(style);

            style = workbook.CreateStyle();
            style.Number = 2; // Number with two decimal places
            ws.Cells["B2"].SetStyle(style);

            Console.WriteLine($"Localization applied: Language property set to '{cultureCode}' and workbook culture updated.");
        }
    }
}
