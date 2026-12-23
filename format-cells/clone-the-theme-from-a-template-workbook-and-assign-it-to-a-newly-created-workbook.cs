using System;
using System.IO;
using Aspose.Cells;

namespace CloneThemeExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the template workbook that contains the desired theme.
            const string templatePath = "Template.xlsx";

            // Path where the new workbook with the cloned theme will be saved.
            const string outputPath = "ClonedThemeWorkbook.xlsx";

            try
            {
                // Verify that the template file exists to avoid FileNotFoundException.
                if (!File.Exists(templatePath))
                {
                    Console.WriteLine($"Template file not found: '{templatePath}'.");
                    return;
                }

                // Load the template workbook.
                Workbook templateWorkbook = new Workbook(templatePath);

                // Create a new empty workbook.
                Workbook newWorkbook = new Workbook();

                // Copy the theme from the template workbook to the new workbook.
                // The CopyTheme method copies all theme-related settings (colors, fonts, etc.).
                newWorkbook.CopyTheme(templateWorkbook);

                // Optional: verify that the theme was copied by checking the Theme property.
                Console.WriteLine("Template workbook theme: " + templateWorkbook.Theme);
                Console.WriteLine("New workbook theme after cloning: " + newWorkbook.Theme);

                // Save the new workbook.
                newWorkbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook with cloned theme saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while cloning the theme:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}