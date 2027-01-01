using System;
using System.IO;
using System.Collections.Generic;
using System.Drawing;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsThemeFromJson
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the JSON file that defines the color scheme.
            // You can pass the path as the first command‑line argument, otherwise use a default file name.
            string jsonPath = args.Length > 0 ? args[0] : "colorscheme.json";

            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"Error: JSON file not found at '{jsonPath}'.");
                return;
            }

            // Read and parse the JSON file.
            Dictionary<string, string> colorMap;
            try
            {
                string jsonContent = File.ReadAllText(jsonPath);
                colorMap = JsonSerializer.Deserialize<Dictionary<string, string>>(jsonContent,
                    new JsonSerializerOptions { PropertyNameCaseInsensitive = true });
                if (colorMap == null || colorMap.Count == 0)
                {
                    Console.WriteLine("Error: JSON file is empty or does not contain a valid dictionary.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error parsing JSON file: {ex.Message}");
                return;
            }

            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Apply each color from the JSON to the corresponding theme color.
            foreach (var kvp in colorMap)
            {
                string key = kvp.Key.Trim();
                string colorValue = kvp.Value.Trim();

                // Try to map the key to a ThemeColorType enum value.
                if (!Enum.TryParse<ThemeColorType>(key, true, out ThemeColorType themeType))
                {
                    Console.WriteLine($"Warning: '{key}' is not a valid ThemeColorType. Skipping.");
                    continue;
                }

                // Convert the color string (e.g., "#FF1122" or "Red") to a System.Drawing.Color.
                Color color;
                try
                {
                    // ColorTranslator supports HTML hex notation and known color names.
                    color = ColorTranslator.FromHtml(colorValue);
                }
                catch (Exception)
                {
                    Console.WriteLine($"Warning: Unable to parse color value '{colorValue}' for key '{key}'. Skipping.");
                    continue;
                }

                // Set the theme color in the workbook.
                try
                {
                    workbook.SetThemeColor(themeType, color);
                    Console.WriteLine($"Set theme color {themeType} to {color}.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error setting theme color for {themeType}: {ex.Message}");
                }
            }

            // Save the workbook with the new theme.
            string outputPath = "ThemedWorkbook.xlsx";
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