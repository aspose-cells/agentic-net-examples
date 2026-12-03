// Title: C# example: extract font colors from Excel cells (fallback for RichTextPortion) using Aspose.Cells and store them in a dictionary
// Common Searches: how to read cell font color with Aspose.Cells in C# when RichTextPortion color is unavailable | Aspose.Cells C# iterate all worksheets and get font colors of cells | store extracted Excel font colors in a dictionary keyed by sheet name and cell address | fallback to cell style font color for RichTextPortion using Aspose.Cells .NET | write extracted font color information to a text file with Aspose.Cells C#
// Tags: Aspose.Cells extract cell font color C# | fallback cell style font color RichTextPortion | iterate worksheets collect font colors Aspose.Cells | store font colors in dictionary Excel C# | export font color data to text file Aspose.Cells

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace RichTextPortionColorExtractor
{
    // The C# program loads an Excel workbook with Aspose.Cells, walks through every worksheet and cell, retrieves each cell's overall font color via its style (used as a fallback because RichTextPortion colors aren't directly exposed), and saves the colors in a dictionary keyed by "SheetName!CellAddress". It then prints the color values to the console and writes them to a text file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Dictionary: key = "SheetName!CellAddress", value = list of colors (one per portion or whole cell).
            var portionColors = new Dictionary<string, List<Color>>();

            // Iterate through all worksheets.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Skip null or empty cells.
                        if (cell == null || cell.Type == CellValueType.IsNull)
                            continue;

                        // Retrieve the cell's style (contains the font information).
                        Style style = cell.GetStyle();

                        // Aspose.Cells does not expose per‑portion font colors directly.
                        // As a fallback, use the cell's overall font color.
                        Color cellColor = style.Font.Color;

                        var colorsInCell = new List<Color> { cellColor };

                        string key = $"{sheet.Name}!{cell.Name}";
                        portionColors[key] = colorsInCell;
                    }
                }
            }

            // Display results.
            Console.WriteLine("Extracted font colors:");
            foreach (var kvp in portionColors)
            {
                Console.Write($"{kvp.Key}: ");
                for (int i = 0; i < kvp.Value.Count; i++)
                {
                    Color c = kvp.Value[i];
                    Console.Write($"Portion{i + 1}=[R:{c.R},G:{c.G},B:{c.B}]");
                    if (i < kvp.Value.Count - 1) Console.Write(", ");
                }
                Console.WriteLine();
            }

            // Write results to a text file.
            const string outputPath = "RichTextPortionColors.txt";
            try
            {
                using (var writer = new StreamWriter(outputPath))
                {
                    foreach (var kvp in portionColors)
                    {
                        writer.Write($"{kvp.Key}: ");
                        for (int i = 0; i < kvp.Value.Count; i++)
                        {
                            Color c = kvp.Value[i];
                            writer.Write($"Portion{i + 1}=[R:{c.R},G:{c.G},B:{c.B}]");
                            if (i < kvp.Value.Count - 1) writer.Write(", ");
                        }
                        writer.WriteLine();
                    }
                }
                Console.WriteLine($"Color information saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write output file: {ex.Message}");
            }
        }
    }
}
