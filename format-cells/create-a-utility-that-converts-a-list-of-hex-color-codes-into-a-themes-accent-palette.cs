using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace HexToThemeAccentPalette
{
    class Program
    {
        /// <summary>
        /// Entry point of the utility.
        /// Usage: HexToThemeAccentPalette.exe <hexColorsFile> <outputWorkbook>
        /// The <hexColorsFile> should contain one hex color code per line (e.g., #FF5733 or FF5733).
        /// The utility will map the first six valid colors to the workbook theme's accent palette.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect arguments.");
                Console.WriteLine("Usage: HexToThemeAccentPalette.exe <hexColorsFile> <outputWorkbook>");
                return;
            }

            string hexFilePath = args[0];
            string outputPath = args[1];

            if (!File.Exists(hexFilePath))
            {
                Console.WriteLine($"Error: The file \"{hexFilePath}\" does not exist.");
                return;
            }

            List<Color> accentColors = new List<Color>();

            try
            {
                foreach (string rawLine in File.ReadAllLines(hexFilePath))
                {
                    string line = rawLine.Trim();

                    // Skip empty lines or comment lines starting with //
                    if (string.IsNullOrEmpty(line) || line.StartsWith("//"))
                        continue;

                    // Ensure the string starts with '#'
                    if (!line.StartsWith("#"))
                        line = "#" + line;

                    // Validate hex length (3, 6, or 8 characters after '#')
                    string hexPart = line.Substring(1);
                    if (hexPart.Length != 3 && hexPart.Length != 6 && hexPart.Length != 8)
                    {
                        Console.WriteLine($"Warning: Invalid hex format \"{rawLine}\" – skipped.");
                        continue;
                    }

                    // Convert to Color
                    Color color;
                    try
                    {
                        color = ColorTranslator.FromHtml(line);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Unable to parse \"{rawLine}\" – {ex.Message}");
                        continue;
                    }

                    accentColors.Add(color);

                    // Excel theme supports exactly six accent colors
                    if (accentColors.Count == 6)
                        break;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading hex colors file: {ex.Message}");
                return;
            }

            if (accentColors.Count == 0)
            {
                Console.WriteLine("No valid hex colors were found. Exiting.");
                return;
            }

            // Create a new workbook (default Xlsx format)
            Workbook workbook = new Workbook();

            // Map accent colors to the workbook theme using SetThemeColor
            ThemeColorType[] accentTypes = new ThemeColorType[]
            {
                ThemeColorType.Accent1,
                ThemeColorType.Accent2,
                ThemeColorType.Accent3,
                ThemeColorType.Accent4,
                ThemeColorType.Accent5,
                ThemeColorType.Accent6
            };

            for (int i = 0; i < accentColors.Count; i++)
            {
                try
                {
                    workbook.SetThemeColor(accentTypes[i], accentColors[i]);
                    Console.WriteLine($"Accent {i + 1} set to {accentColors[i]}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error setting accent {i + 1}: {ex.Message}");
                }
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}