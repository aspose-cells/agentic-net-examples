using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

namespace RemoveSlicersFromTable
{
    class Program
    {
        /// <summary>
        /// Removes all slicers that are linked to a specific ListObject (table) in a workbook.
        /// </summary>
        /// <param name="args">Command‑line arguments (not used).</param>
        static void Main(string[] args)
        {
            // Path to the source workbook. Adjust as needed.
            const string inputPath = "input.xlsx";
            // Path where the modified workbook will be saved.
            const string outputPath = "output.xlsx";
            // Name of the table whose slicers should be removed.
            const string targetTableName = "MyTable";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook.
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

            // Iterate through all worksheets because a table (and its slicers) can reside on any sheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Find the ListObject (table) with the specified name on this sheet.
                ListObject targetTable = null;
                foreach (ListObject lo in sheet.ListObjects)
                {
                    // In Aspose.Cells the table name is accessed via DisplayName.
                    if (string.Equals(lo.DisplayName, targetTableName, StringComparison.OrdinalIgnoreCase))
                    {
                        targetTable = lo;
                        break;
                    }
                }

                // If the table does not exist on this sheet, continue to the next sheet.
                if (targetTable == null)
                    continue;

                // The sheet contains the target table – now examine its slicers.
                SlicerCollection slicers = sheet.Slicers;

                // Remove slicers that are linked to the target table.
                // Iterate backwards so that removing an item does not affect the next index.
                for (int i = slicers.Count - 1; i >= 0; i--)
                {
                    Slicer slicer = slicers[i];
                    try
                    {
                        // Aspose.Cells does not expose a direct Table property on Slicer.
                        // Use a heuristic: slicer name often contains the table name.
                        if (!string.IsNullOrEmpty(slicer.Name) &&
                            slicer.Name.IndexOf(targetTable.DisplayName, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            slicers.RemoveAt(i);
                            Console.WriteLine($"Removed slicer \"{slicer.Name}\" (heuristic match) from worksheet \"{sheet.Name}\".");
                        }
                    }
                    catch (Exception innerEx)
                    {
                        // If any unexpected error occurs, skip this slicer but log the issue.
                        Console.WriteLine($"Skipped slicer \"{slicer.Name}\" on worksheet \"{sheet.Name}\": {innerEx.Message}");
                    }
                }
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}