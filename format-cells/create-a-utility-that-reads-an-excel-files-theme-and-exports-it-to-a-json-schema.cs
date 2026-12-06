// Title: Export an Excel workbook's theme colors to a JSON file using Aspose.Cells for .NET
// Common Searches: how to extract Excel theme colors with Aspose.Cells in C# and save as JSON | C# program to read workbook theme palette and generate a JSON schema using Aspose.Cells | Aspose.Cells getThemeColor enumeration and export the values to a JSON file | command‑line tool to convert an Excel theme to JSON with Aspose.Cells .NET | retrieve Excel theme name and colors as hex strings using Aspose.Cells in C#
// Tags: Aspose.Cells export workbook theme to JSON | C# get Excel theme colors Aspose.Cells | ThemeColorType enumeration to hex Aspose.Cells | serialize Excel theme palette as JSON .NET | command line Excel theme extractor Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExcelThemeExporter
{
    // The utility loads an Excel workbook with Aspose.Cells, optionally reads the theme name, iterates over all ThemeColorType values to obtain System.Drawing.Color objects, converts each color to a hex string, builds a dictionary containing the theme name and color map, serializes the dictionary to indented JSON, and writes the output to a .json file specified via command‑line arguments.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: ExcelThemeExporter.exe <inputExcelPath> [outputJsonPath]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath;
            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                outputPath = Path.ChangeExtension(inputPath, ".json");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare a dictionary to hold theme information
                var themeInfo = new Dictionary<string, object>();

                // Optional: capture the theme name if the property exists (Aspose.Cells provides a Theme property)
                // This is guarded with a try/catch because older versions may not expose it.
                try
                {
                    var themeNameProp = workbook.GetType().GetProperty("Theme");
                    if (themeNameProp != null)
                    {
                        var themeName = themeNameProp.GetValue(workbook) as string;
                        themeInfo["ThemeName"] = themeName ?? "Default";
                    }
                }
                catch
                {
                    // Ignore if the property is unavailable
                }

                // Extract all theme colors defined by ThemeColorType enum
                var colors = new Dictionary<string, string>();
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
                {
                    // GetThemeColor returns a System.Drawing.Color
                    System.Drawing.Color color = workbook.GetThemeColor(type);
                    // Store as hex string (e.g., #FF112233)
                    string hex = $"#{color.A:X2}{color.R:X2}{color.G:X2}{color.B:X2}";
                    colors[type.ToString()] = hex;
                }

                themeInfo["Colors"] = colors;

                // Serialize to JSON with indentation for readability
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(themeInfo, jsonOptions);

                // Write JSON to file
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Theme exported successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
