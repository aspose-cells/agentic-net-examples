// Title: How to export an Excel workbook's theme color palette to JSON with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export workbook theme colors to a JSON file | How to retrieve Excel theme palette using Aspose.Cells GetThemeColor | Save Excel theme color palette as JSON with Aspose.Cells .NET | Aspose.Cells GetThemeColor enumeration example in C# | Export Excel theme colors for documentation using Aspose.Cells
// Tags: Aspose.Cells GetThemeColor JSON export | Excel theme palette extraction .NET | serialize theme colors to JSON C# | retrieve workbook theme colors Aspose.Cells | theme color palette documentation JSON

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExportThemePalette
{
    // The example loads an Excel workbook (creating a minimal one if missing), iterates through all ThemeColorType values with Workbook.GetThemeColor, captures each color's index, type name, and RGB hex value, serializes the collection to indented JSON, and writes the result to a theme_palette.json file placed beside the source workbook, then disposes the workbook resources.
    class Program
    {
        // DTO for JSON serialization of theme colors
        public class ThemeColorInfo
        {
            public int Index { get; set; }
            public string ColorType { get; set; } = string.Empty;
            public string Rgb { get; set; } = string.Empty;
            public double Tint { get; set; } = 0.0; // Tint not exposed; default to 0
        }

        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine the source workbook file
            // ------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsx";

            // Ensure the workbook exists; create a minimal one if missing
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"File \"{workbookPath}\" not found. Creating a new workbook with default theme.");
                var newWb = new Workbook();
                newWb.Save(workbookPath, SaveFormat.Xlsx);
                newWb.Dispose();
            }

            Workbook workbook = null;
            try
            {
                // ------------------------------------------------------------
                // 2. Load the workbook
                // ------------------------------------------------------------
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 3. Retrieve theme colors via GetThemeColor for each ThemeColorType
                // ------------------------------------------------------------
                var palette = new List<ThemeColorInfo>();
                var types = Enum.GetValues(typeof(ThemeColorType));

                int index = 0;
                foreach (ThemeColorType type in types)
                {
                    try
                    {
                        Color color = workbook.GetThemeColor(type);
                        palette.Add(new ThemeColorInfo
                        {
                            Index = index,
                            ColorType = type.ToString(),
                            Rgb = ColorTranslator.ToHtml(color),
                            Tint = 0.0 // Tint information not available via API
                        });
                    }
                    catch (Exception innerEx)
                    {
                        Console.WriteLine($"Unable to retrieve theme color for {type}: {innerEx.Message}");
                    }
                    index++;
                }

                // ------------------------------------------------------------
                // 4. Serialize to JSON
                // ------------------------------------------------------------
                string jsonOutput = JsonSerializer.Serialize(palette, new JsonSerializerOptions { WriteIndented = true });

                // ------------------------------------------------------------
                // 5. Write JSON to file
                // ------------------------------------------------------------
                string jsonPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? string.Empty, "theme_palette.json");
                try
                {
                    File.WriteAllText(jsonPath, jsonOutput);
                    Console.WriteLine($"Theme palette exported successfully to \"{jsonPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to write JSON file: {ex.Message}");
                }
            }
            finally
            {
                // ------------------------------------------------------------
                // 6. Clean up
                // ------------------------------------------------------------
                workbook?.Dispose();
            }
        }
    }
}
