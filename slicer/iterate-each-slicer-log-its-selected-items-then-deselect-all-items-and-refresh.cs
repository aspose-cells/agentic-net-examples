// Title: C# Aspose.Cells example to enumerate slicers, log selected items, deselect them, and refresh linked pivots in an Excel workbook
// Common Searches: how to enumerate slicer items and clear selections with Aspose.Cells in C# | Aspose.Cells C# code to log slicer selected values and refresh workbook | example for deselecting all slicer items and refreshing pivot tables using Aspose.Cells .NET | iterate through slicer caches in an Excel file with Aspose.Cells and output selection state | C# program to process slicers, deselect items and save modified workbook using Aspose.Cells
// Tags: enumerate slicer cache items Aspose.Cells | log slicer selection state C# | deselect slicer items programmatically .NET | refresh pivot tables after slicer update Aspose.Cells | process all slicers in Excel workbook using Aspose.Cells | save modified workbook after slicer changes C# | Aspose.Cells slicer cache manipulation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace SlicerProcessor
{
    // The sample loads an Excel workbook, iterates through each worksheet's slicer collection, accesses each slicer's cache, logs every item's value and whether it is selected, clears any selected items, refreshes all linked pivot tables or charts, and saves the updated workbook to a new file.
    class Program
    {
        static int Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return 1;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the slicer collection for the current worksheet
                    SlicerCollection slicers = sheet.Slicers;

                    // Process each slicer
                    for (int s = 0; s < slicers.Count; s++)
                    {
                        Slicer slicer = slicers[s];
                        SlicerCache cache = slicer.SlicerCache;

                        if (cache == null)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\", Slicer index {s}: No associated SlicerCache.");
                            continue;
                        }

                        Console.WriteLine($"Worksheet \"{sheet.Name}\", Slicer \"{slicer.Name}\" (Cache: {cache.Name})");

                        // Iterate through all items in the slicer cache
                        SlicerCacheItemCollection items = cache.SlicerCacheItems;
                        for (int i = 0; i < items.Count; i++)
                        {
                            SlicerCacheItem item = items[i];
                            Console.WriteLine($"  Item {i}: Value=\"{item.Value}\", Selected={item.Selected}");

                            // Deselect the item
                            if (item.Selected)
                            {
                                item.Selected = false;
                            }
                        }
                    }
                }

                // Refresh all pivot tables/charts that may be linked to slicers
                workbook.Worksheets.RefreshAll();

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Modified workbook saved to \"{outputPath}\".");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
        }
    }
}
