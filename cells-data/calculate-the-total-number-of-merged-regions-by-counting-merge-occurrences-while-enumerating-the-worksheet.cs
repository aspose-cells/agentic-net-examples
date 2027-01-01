// Title: Count distinct merged regions in an Excel worksheet with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells count unique merged ranges in a worksheet | How to get total number of merged cells using Aspose.Cells .NET | Aspose.Cells enumerate merged areas and avoid duplicates in C# | Calculate merged region count from used range with Aspose.Cells | Retrieve merged region count from first worksheet Aspose.Cells C#
// Tags: Aspose.Cells merged region enumeration | C# GetMergedRange usage | Excel merged area detection Aspose | Aspose.Cells worksheet merged count | hashset for distinct merged ranges .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace MergedRegionsCounter
{
    // The example loads an Excel workbook, checks the first worksheet, iterates through its used range, uses each cell's GetMergedRange to obtain the top‑left coordinates of the merged block, stores those coordinates in a case‑insensitive HashSet to ensure each merged region is counted once, and finally outputs the total number of distinct merged regions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path (default to "input.xlsx")
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify that the file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Store unique identifiers of merged regions (top‑left cell address)
                HashSet<string> mergedRegionKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // Determine the used range to limit iteration
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                // Iterate through all cells in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Skip cells that are not part of a merged region
                        if (!cell.IsMerged)
                            continue;

                        // Get the merged range this cell belongs to
                        // Fully qualify the Range type to avoid ambiguity with System.Range
                        Aspose.Cells.Range mergedRange = cell.GetMergedRange();

                        // Use the address of the first cell in the merged range as a unique key
                        string key = $"{mergedRange.FirstRow}:{mergedRange.FirstColumn}";
                        mergedRegionKeys.Add(key);
                    }
                }

                Console.WriteLine($"Total number of merged regions in worksheet \"{worksheet.Name}\": {mergedRegionKeys.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
