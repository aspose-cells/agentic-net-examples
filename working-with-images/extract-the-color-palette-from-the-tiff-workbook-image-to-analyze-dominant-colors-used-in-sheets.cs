// Title: Extract dominant cell colors from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to list all cell foreground and background colors in an Excel file with Aspose.Cells C# | C# code to count color usage across worksheets using Aspose.Cells | retrieve ARGB values of cell styles in a workbook with Aspose.Cells .NET | find most frequent cell colors in an Excel workbook programmatically | extract color palette from Excel workbook cells using Aspose.Cells API
// Tags: Aspose.Cells extract cell style colors | C# count cell foreground and background colors | Excel workbook dominant color analysis | cell style ARGB extraction Aspose.Cells | color usage frequency dictionary .NET

using System;
using System.Collections.Generic;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace ExtractTiffPalette
{
    // The sample loads an Excel workbook with Aspose.Cells, walks through every used cell in each worksheet, gathers foreground and solid background colors from the cell styles, stores ARGB values in a frequency dictionary, sorts them by occurrence, and outputs the top ten dominant colors with their ARGB codes and usage counts.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: ExtractTiffPalette <excel-file-path>");
                return;
            }

            string excelPath = args[0];
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: File not found – {excelPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Dictionary to hold color frequencies (ARGB -> count)
                Dictionary<int, int> colorFrequency = new Dictionary<int, int>();

                // Process each worksheet
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    Console.WriteLine($"Processing sheet \"{sheet.Name}\"...");

                    try
                    {
                        Cells cells = sheet.Cells;
                        int maxRow = cells.MaxDataRow;
                        int maxCol = cells.MaxDataColumn;

                        // Iterate through used cells and collect foreground/background colors
                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = cells[row, col];
                                if (cell == null) continue;

                                Style style = cell.GetStyle();

                                // Foreground color
                                Color fg = style.ForegroundColor;
                                if (fg.A != 0)
                                {
                                    int argb = fg.ToArgb();
                                    if (colorFrequency.ContainsKey(argb))
                                        colorFrequency[argb]++;
                                    else
                                        colorFrequency[argb] = 1;
                                }

                                // Background color (if solid fill)
                                if (style.Pattern == BackgroundType.Solid)
                                {
                                    Color bg = style.BackgroundColor;
                                    if (bg.A != 0)
                                    {
                                        int argb = bg.ToArgb();
                                        if (colorFrequency.ContainsKey(argb))
                                            colorFrequency[argb]++;
                                        else
                                            colorFrequency[argb] = 1;
                                    }
                                }
                            }
                        }
                    }
                    catch (Exception exSheet)
                    {
                        Console.WriteLine($"Error processing sheet \"{sheet.Name}\": {exSheet.Message}");
                    }
                }

                // Output the dominant colors
                Console.WriteLine("\n=== Dominant Colors Across All Sheets ===");
                if (colorFrequency.Count == 0)
                {
                    Console.WriteLine("No colors were found.");
                }
                else
                {
                    // Sort by frequency descending
                    var sortedColors = new List<KeyValuePair<int, int>>(colorFrequency);
                    sortedColors.Sort((a, b) => b.Value.CompareTo(a.Value));

                    int topCount = Math.Min(10, sortedColors.Count);
                    for (int i = 0; i < topCount; i++)
                    {
                        int argb = sortedColors[i].Key;
                        int count = sortedColors[i].Value;
                        Color c = Color.FromArgb(argb);
                        Console.WriteLine($"{i + 1}. ARGB=0x{argb:X8}  (R={c.R}, G={c.G}, B={c.B})  – Used {count} time(s)");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
