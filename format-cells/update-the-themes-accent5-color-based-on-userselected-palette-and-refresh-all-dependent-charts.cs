using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace UpdateThemeAccent5
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prompt user for the new Accent5 color (hex format, e.g., #FF5733)
                Console.WriteLine("Enter the new Accent5 color in HEX format (e.g., #FF5733):");
                string hexInput = Console.ReadLine()?.Trim();

                if (string.IsNullOrEmpty(hexInput))
                {
                    Console.WriteLine("No color entered. Operation aborted.");
                    return;
                }

                // Ensure the string starts with '#'
                if (!hexInput.StartsWith("#"))
                {
                    hexInput = "#" + hexInput;
                }

                // Convert HEX string to System.Drawing.Color
                Color newAccentColor;
                try
                {
                    newAccentColor = ColorTranslator.FromHtml(hexInput);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Invalid color format: {ex.Message}");
                    return;
                }

                // Update the theme's Accent5 color using the proper API
                try
                {
                    workbook.SetThemeColor(ThemeColorType.Accent5, newAccentColor);
                    Console.WriteLine($"Accent5 color updated to {newAccentColor}.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error updating theme color: {ex.Message}");
                    return;
                }

                // Inform about chart updates (charts automatically reflect theme changes)
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Chart chart in sheet.Charts)
                    {
                        try
                        {
                            Console.WriteLine($"Chart \"{chart.Name}\" on sheet \"{sheet.Name}\" will use the updated theme.");
                        }
                        catch (Exception chartEx)
                        {
                            Console.WriteLine($"Error processing chart \"{chart.Name}\" on sheet \"{sheet.Name}\": {chartEx.Message}");
                        }
                    }
                }

                // Save the modified workbook
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}