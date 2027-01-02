using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace MergedRegionCounter
{
    class Program
    {
        /// <summary>
        /// Counts the total number of merged regions in a worksheet.
        /// The method iterates through all used cells, checks the IsMerged flag,
        /// and uses the top‑left cell of each merged range to ensure each region
        /// is counted only once.
        /// </summary>
        /// <param name="worksheet">The worksheet to examine.</param>
        /// <returns>The number of distinct merged regions.</returns>
        static int CountMergedRegions(Worksheet worksheet)
        {
            // Store unique identifiers of merged ranges (row, column of the top‑left cell)
            var uniqueMergedStarts = new HashSet<string>();

            // Get the cells collection
            Cells cells = worksheet.Cells;

            // Iterate through all used cells to avoid scanning the entire sheet (which could be huge)
            foreach (Cell cell in cells)
            {
                // If the cell participates in a merged region
                if (cell.IsMerged)
                {
                    // Retrieve the merged range that this cell belongs to
                    Aspose.Cells.Range mergedRange = cell.GetMergedRange();

                    // The top‑left cell uniquely identifies the merged region
                    string key = $"{mergedRange.FirstRow},{mergedRange.FirstColumn}";
                    uniqueMergedStarts.Add(key);
                }
            }

            return uniqueMergedStarts.Count;
        }

        static void Main(string[] args)
        {
            // Determine the input file path.
            // If a path is supplied as the first argument, use it; otherwise create a demo workbook.
            string inputPath = args.Length > 0 ? args[0] : string.Empty;

            Workbook workbook = null;

            if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a demo workbook with a few merged regions
                try
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Demo";

                    // Merge A1:B2
                    ws.Cells.CreateRange("A1", "B2").Merge();

                    // Merge C3:E3
                    ws.Cells.CreateRange("C3", "E3").Merge();

                    // Merge G5:G7
                    ws.Cells.CreateRange("G5", "G7").Merge();

                    // Save the demo workbook for reference (optional)
                    string demoPath = "DemoMergedRegions.xlsx";
                    workbook.Save(demoPath);
                    Console.WriteLine($"Created demo workbook with merged regions and saved as \"{demoPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create demo workbook: {ex.Message}");
                    return;
                }
            }

            if (workbook == null)
            {
                Console.WriteLine("Workbook is not initialized.");
                return;
            }

            // Use the first worksheet for counting
            Worksheet worksheet = workbook.Worksheets[0];
            int mergedCount = 0;
            try
            {
                mergedCount = CountMergedRegions(worksheet);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while counting merged regions: {ex.Message}");
                return;
            }

            Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains {mergedCount} merged region(s).");
        }
    }
}