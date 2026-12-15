// Title: How to delete Excel slicers that start with "Region" using Aspose.Cells for .NET and save the workbook as XLSX
// Common Searches: c# Aspose.Cells remove slicer with name prefix Region from workbook | how to delete slicers that start with a specific text in Excel using Aspose.Cells .NET | iterate worksheets and remove slicers by name in Aspose.Cells C# example | save modified Excel file as .xlsx after removing slicers with Aspose.Cells | remove multiple slicers sharing the same prefix using Aspose.Cells API
// Tags: remove slicers by name prefix Aspose.Cells | Aspose.Cells SlicerCollection removal | delete Excel slicer Region C# | save workbook as XLSX Aspose.Cells | iterate worksheets Aspose.Cells slicer

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;   // Required for Slicer and SlicerCollection

namespace RemoveRegionSlicers
{
    // The sample program loads a workbook, loops through each worksheet's SlicerCollection, and removes any slicer whose Name begins with "Region" (case‑insensitive). After the removals, the workbook is saved in XLSX format and resources are properly disposed.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RemoveRegionSlicers <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: \"{inputPath}\"");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            try
            {
                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the slicer collection for the current worksheet
                    SlicerCollection slicers = sheet.Slicers;

                    // Remove slicers whose name starts with "Region"
                    // Iterate backwards because we are modifying the collection
                    for (int i = slicers.Count - 1; i >= 0; i--)
                    {
                        Slicer slicer = slicers[i];
                        string slicerName = slicer.Name ?? string.Empty;

                        if (slicerName.StartsWith("Region", StringComparison.OrdinalIgnoreCase))
                        {
                            slicers.RemoveAt(i);
                            Console.WriteLine($"Removed slicer \"{slicerName}\" from worksheet \"{sheet.Name}\".");
                        }
                    }
                }

                // Save the modified workbook in XLSX format
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
            finally
            {
                // Ensure resources are released
                workbook?.Dispose();
            }
        }
    }
}
