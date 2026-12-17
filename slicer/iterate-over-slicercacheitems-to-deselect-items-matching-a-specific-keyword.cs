// Title: How to deselect specific slicer items by keyword in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells deselect slicer items that match a given text | programmatically clear slicer selection for a keyword in Excel with Aspose.Cells | iterate SlicerCacheItemCollection and set Selected = false based on item value | remove specific slicer cache item using Aspose.Cells .NET API | refresh all slicers then deselect items by label in C#
// Tags: Aspose.Cells slicer cache item removal | C# SlicerCacheItemCollection handling | Excel slicer item selection by label | refresh all slicers Aspose.Cells | save workbook after slicer changes

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace SlicerCacheItemDeselector
{
    // The example loads an Excel file with Aspose.Cells, refreshes all pivot tables and slicers, then walks through each worksheet's slicers. For each slicer it accesses its SlicerCache and iterates the SlicerCacheItemCollection, comparing each item's Value to a user‑provided keyword (case‑insensitive). Matching items have their Selected property set to false, effectively deselecting them. The program logs each change, reports if no matches are found, and saves the updated workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: SlicerCacheItemDeselector <input.xlsx> <keyword> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string keyword = args[1];
            string outputPath = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Ensure all pivot tables and slicers are refreshed
                workbook.Worksheets.RefreshAll();

                // Iterate through all worksheets to find slicers
                bool anySlicerProcessed = false;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Slicers collection may be empty; safe to iterate anyway
                    foreach (Slicer slicer in sheet.Slicers)
                    {
                        // Access the slicer cache
                        SlicerCache cache = slicer.SlicerCache;
                        if (cache == null)
                        {
                            Console.WriteLine($"Warning: Slicer \"{slicer.Name}\" on sheet \"{sheet.Name}\" has no cache.");
                            continue;
                        }

                        SlicerCacheItemCollection items = cache.SlicerCacheItems;
                        if (items == null || items.Count == 0)
                        {
                            Console.WriteLine($"Info: Slicer \"{slicer.Name}\" on sheet \"{sheet.Name}\" contains no items.");
                            continue;
                        }

                        // Deselect items whose Value matches the keyword (case‑insensitive)
                        for (int i = 0; i < items.Count; i++)
                        {
                            SlicerCacheItem item = items[i];
                            if (item == null)
                                continue;

                            // The Value property returns the label text shown in the slicer
                            string itemValue = item.Value?.ToString() ?? string.Empty;
                            if (string.Equals(itemValue, keyword, StringComparison.OrdinalIgnoreCase))
                            {
                                // Deselect the item
                                item.Selected = false;
                                Console.WriteLine($"Deselected item \"{itemValue}\" in slicer \"{slicer.Name}\" (sheet \"{sheet.Name}\").");
                                anySlicerProcessed = true;
                            }
                        }
                    }
                }

                if (!anySlicerProcessed)
                {
                    Console.WriteLine($"No slicer items matching the keyword \"{keyword}\" were found.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
