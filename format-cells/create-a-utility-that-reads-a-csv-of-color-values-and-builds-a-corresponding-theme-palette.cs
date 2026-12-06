// Title: Create a custom Excel theme palette from a CSV of colors using Aspose.Cells in C#
// Common Searches: how to load color values from a CSV and set Excel theme palette with Aspose.Cells C# | Aspose.Cells ChangePalette example reading hex and RGB colors from file | C# program to generate Excel workbook with custom palette based on CSV data | parse CSV color definitions and apply them to workbook palette indices using Aspose.Cells
// Tags: Aspose.Cells ChangePalette CSV integration | C# custom Excel theme palette generation | CSV color definitions to workbook palette | hex and RGB color parsing Aspose.Cells | populate workbook palette indices programmatically | Excel theme palette demo worksheet Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace ThemePaletteBuilder
{
    // The utility reads a CSV file where each line defines a palette index and a color (either as a hex string or separate R,G,B components). It validates and converts the values to System.Drawing.Color objects, then uses Aspose.Cells' Workbook.ChangePalette method to assign the colors to the corresponding palette slots (0‑55). A demonstration worksheet visualizes every palette entry, and the workbook is saved as an .xlsx file. The program logs warnings for malformed lines and handles optional output path arguments.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ThemePaletteBuilder <colors.csv> [output.xlsx]");
                return;
            }

            string csvPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "ThemePalette.xlsx";

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // Create a new workbook – the palette belongs to the workbook instance.
                Workbook workbook = new Workbook();

                // Process each line of the CSV.
                int lineNumber = 0;
                foreach (string rawLine in File.ReadLines(csvPath))
                {
                    lineNumber++;
                    string line = rawLine.Trim();

                    // Skip empty lines or comment lines starting with '#'
                    if (string.IsNullOrEmpty(line) || line.StartsWith("#"))
                        continue;

                    string[] parts = line.Split(',');

                    if (parts.Length < 2)
                    {
                        Console.WriteLine($"Warning: Line {lineNumber} ignored – not enough columns.");
                        continue;
                    }

                    // Parse palette index
                    if (!int.TryParse(parts[0].Trim(), out int index) || index < 0 || index > 55)
                    {
                        Console.WriteLine($"Warning: Line {lineNumber} ignored – invalid palette index '{parts[0]}'.");
                        continue;
                    }

                    Color color;

                    if (parts.Length == 2) // Hex format: index,HexColor
                    {
                        string hex = parts[1].Trim().TrimStart('#');
                        if (hex.Length != 6 && hex.Length != 8)
                        {
                            Console.WriteLine($"Warning: Line {lineNumber} ignored – invalid hex color '{parts[1]}'.");
                            continue;
                        }

                        // If 8 characters, assume ARGB; otherwise assume RGB with full opacity.
                        if (hex.Length == 8)
                        {
                            if (!int.TryParse(hex, System.Globalization.NumberStyles.HexNumber, null, out int argb))
                            {
                                Console.WriteLine($"Warning: Line {lineNumber} ignored – cannot parse ARGB '{hex}'.");
                                continue;
                            }
                            color = Color.FromArgb(argb);
                        }
                        else // 6 characters
                        {
                            if (!int.TryParse(hex, System.Globalization.NumberStyles.HexNumber, null, out int rgb))
                            {
                                Console.WriteLine($"Warning: Line {lineNumber} ignored – cannot parse RGB '{hex}'.");
                                continue;
                            }
                            int r = (rgb >> 16) & 0xFF;
                            int g = (rgb >> 8) & 0xFF;
                            int b = rgb & 0xFF;
                            color = Color.FromArgb(r, g, b);
                        }
                    }
                    else if (parts.Length >= 4) // Index,R,G,B
                    {
                        if (!int.TryParse(parts[1].Trim(), out int r) ||
                            !int.TryParse(parts[2].Trim(), out int g) ||
                            !int.TryParse(parts[3].Trim(), out int b))
                        {
                            Console.WriteLine($"Warning: Line {lineNumber} ignored – invalid RGB components.");
                            continue;
                        }

                        // Clamp values to 0‑255 just in case
                        r = Math.Clamp(r, 0, 255);
                        g = Math.Clamp(g, 0, 255);
                        b = Math.Clamp(b, 0, 255);
                        color = Color.FromArgb(r, g, b);
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Line {lineNumber} ignored – unsupported column count.");
                        continue;
                    }

                    // Apply the color to the workbook palette.
                    try
                    {
                        workbook.ChangePalette(color, index);
                        Console.WriteLine($"Palette index {index} set to #{color.R:X2}{color.G:X2}{color.B:X2}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error: Failed to set palette index {index} on line {lineNumber}: {ex.Message}");
                    }
                }

                // OPTIONAL: Demonstrate the new palette by filling a sample sheet.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "PaletteDemo";

                // Create a style that uses each palette entry as background.
                for (int i = 0; i < 56; i++)
                {
                    int row = i / 8;
                    int col = i % 8;

                    // Create a style that uses the palette color as foreground.
                    Style style = workbook.CreateStyle();
                    style.ForegroundColor = workbook.Colors[i];
                    style.Pattern = BackgroundType.Solid;

                    // Apply style to a cell.
                    Cell cell = sheet.Cells[row, col];
                    cell.PutValue($"Idx {i}");
                    cell.SetStyle(style);
                }

                // Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
