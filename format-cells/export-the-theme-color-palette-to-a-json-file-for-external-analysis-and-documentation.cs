// Title: Export Excel workbook theme color palette to a JSON file with Aspose.Cells for .NET (C#)
// Common Searches: how to extract Excel theme colors to a JSON file using Aspose.Cells in C# | Aspose.Cells C# export workbook theme palette as JSON | C# code to get ARGB values of Excel theme colors with Aspose.Cells | save Excel theme color palette to JSON using the Aspose.Cells .NET library | retrieve ThemeColorType values from a workbook and serialize to JSON in C#
// Tags: Aspose.Cells GetThemeColor JSON export | export workbook theme palette .NET | serialize Excel theme colors System.Text.Json | ThemeColorType enumeration Aspose.Cells usage | C# extract theme color ARGB values

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExportThemePalette
{
    // Simple DTO for JSON serialization
    // The example loads an Excel workbook (or creates a default one if the file is missing), iterates through all ThemeColorType values, obtains each color via Workbook.GetThemeColor, captures the index, type name, a default tint, and the ARGB hex string in ThemeColorInfo objects, serializes the collection to indented JSON using System.Text.Json, and writes the result to a specified JSON file.
    public class ThemeColorInfo
    {
        public int Index { get; set; }
        public string ColorType { get; set; } = string.Empty;
        public double Tint { get; set; }
        public string ColorArgb { get; set; } = string.Empty; // Hex representation of the color
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExportThemePalette <excel-file-path> [output-json-path]");
                return;
            }

            string excelPath = args[0];
            string jsonPath = args.Length > 1 ? args[1] : "theme_palette.json";

            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;

            try
            {
                if (File.Exists(excelPath))
                {
                    // Load the workbook from the supplied file
                    workbook = new Workbook(excelPath);
                }
                else
                {
                    Console.WriteLine($"File \"{excelPath}\" not found. Creating a new workbook with default theme.");
                    workbook = new Workbook();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Extract theme colors. Since Workbook.Theme returns a string in this API version,
            // we retrieve colors via GetThemeColor for each ThemeColorType.
            List<ThemeColorInfo> palette = new List<ThemeColorInfo>();

            try
            {
                ThemeColorType[] types = (ThemeColorType[])Enum.GetValues(typeof(ThemeColorType));
                for (int i = 0; i < types.Length; i++)
                {
                    ThemeColorType type = types[i];
                    // Get the actual color for the theme type
                    System.Drawing.Color color = workbook.GetThemeColor(type);

                    ThemeColorInfo info = new ThemeColorInfo
                    {
                        Index = i,
                        ColorType = type.ToString(),
                        Tint = 0.0, // Tint information is not exposed via this API; default to 0
                        ColorArgb = $"#{color.A:X2}{color.R:X2}{color.G:X2}{color.B:X2}"
                    };
                    palette.Add(info);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error extracting theme colors: {ex.Message}");
                return;
            }

            // Serialize the palette to JSON with indentation for readability.
            var jsonOptions = new JsonSerializerOptions
            {
                WriteIndented = true
            };

            string jsonString;
            try
            {
                jsonString = JsonSerializer.Serialize(palette, jsonOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error serializing to JSON: {ex.Message}");
                return;
            }

            // Write JSON to the output file.
            try
            {
                File.WriteAllText(jsonPath, jsonString);
                Console.WriteLine($"Theme palette exported successfully to \"{jsonPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error writing JSON file: {ex.Message}");
            }
        }
    }
}
