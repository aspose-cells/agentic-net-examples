// Title: How to highlight duplicate values in a named range of an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells highlight duplicate cells in a specific named range | Find and format duplicate entries within a named range using Aspose.Cells .NET | Aspose.Cells example to count and color duplicate values in an Excel named range | How to apply yellow background to duplicate values in a named range with Aspose.Cells | Detect duplicate strings in a named range and style them using Aspose.Cells C#
// Tags: Aspose.Cells duplicate cell detection | style duplicate values Aspose.Cells | named range processing Aspose.Cells .NET | Excel duplicate highlighting C# | range value aggregation Aspose.Cells

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// Loads an Excel workbook, retrieves a user‑specified named range, counts each cell's string value case‑insensitively, applies a solid yellow style to cells whose values occur more than once, saves the modified file, and reports the number of duplicates highlighted.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 1) Input Excel file path
        // 2) Named range name to search for duplicates
        // 3) Output Excel file path
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <NamedRange> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string rangeName = args[1];
        string outputPath = args[2];

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Work with the first worksheet (adjust if needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the named range definition from the workbook's name collection
            NameCollection names = workbook.Worksheets.Names;
            Name namedRange = names[rangeName];
            if (namedRange == null)
            {
                Console.WriteLine($"Error: Named range \"{rangeName}\" not found in the workbook.");
                return;
            }

            // Create a Range object from the named range's address
            Aspose.Cells.Range range = worksheet.Cells.CreateRange(namedRange.RefersTo);
            if (range == null)
            {
                Console.WriteLine($"Error: Unable to create a Range from \"{namedRange.RefersTo}\".");
                return;
            }

            // First pass: count occurrences of each cell value (case‑insensitive)
            Dictionary<string, int> valueCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int r = 0; r < range.RowCount; r++)
            {
                for (int c = 0; c < range.ColumnCount; c++)
                {
                    Cell cell = range[r, c];
                    if (cell == null) continue;
                    if (cell.Type == CellValueType.IsNull) continue;

                    string key = cell.StringValue ?? string.Empty;
                    if (valueCounts.ContainsKey(key))
                        valueCounts[key]++;
                    else
                        valueCounts[key] = 1;
                }
            }

            // Prepare a style for highlighting duplicates
            Style dupStyle = workbook.CreateStyle();
            dupStyle.ForegroundColor = Color.Yellow;
            dupStyle.Pattern = BackgroundType.Solid;

            // Second pass: apply the highlight style to duplicate cells
            int duplicateCount = 0;
            for (int r = 0; r < range.RowCount; r++)
            {
                for (int c = 0; c < range.ColumnCount; c++)
                {
                    Cell cell = range[r, c];
                    if (cell == null) continue;
                    if (cell.Type == CellValueType.IsNull) continue;

                    string key = cell.StringValue ?? string.Empty;
                    if (valueCounts.TryGetValue(key, out int cnt) && cnt > 1)
                    {
                        cell.SetStyle(dupStyle);
                        duplicateCount++;
                    }
                }
            }

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. Duplicates highlighted: {duplicateCount}");
            Console.WriteLine($"Output saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
