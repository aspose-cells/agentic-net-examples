// Title: Remove multiple slicers by name from an Excel workbook and detach pivot connections using Aspose.Cells for .NET
// Common Searches: asp.net remove slicer from worksheet using Aspose.Cells | how to delete slicers by name in an Excel file with Aspose.Cells C# | detach pivot table connections before removing a slicer with Aspose.Cells | iterate through all worksheets to delete specific slicers Aspose.Cells | log slicer removal results while processing an Excel workbook in C# | bulk delete slicers from an Excel workbook using Aspose.Cells API
// Tags: Aspose.Cells slicer deletion C# | detach pivot table connections Aspose.Cells | iterate worksheets slicer collection Aspose.Cells | bulk slicer removal Excel Aspose.Cells | log slicer removal results C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;

namespace SlicerRemovalDemo
{
    // The example loads an Excel workbook, loops through every worksheet, and for each slicer name in a predefined list it searches the worksheet's SlicerCollection, optionally detaches any linked pivot tables, removes the slicer, logs the outcome, and finally saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // List of slicer names to be removed
            List<string> slicerNamesToRemove = new List<string>
            {
                "Slicer1",
                "Slicer2",
                "Slicer3"
            };

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets because slicers can be on any sheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the slicer collection for the current worksheet
                    SlicerCollection slicers = sheet.Slicers;

                    // If there are no slicers on this sheet, continue to next sheet
                    if (slicers == null || slicers.Count == 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains no slicers.");
                        continue;
                    }

                    // Process each slicer name that we want to remove
                    foreach (string slicerName in slicerNamesToRemove)
                    {
                        // Find the slicer index by name
                        int slicerIndex = -1;
                        for (int i = 0; i < slicers.Count; i++)
                        {
                            Slicer s = slicers[i];
                            // The Slicer class exposes a Name property
                            if (string.Equals(s.Name, slicerName, StringComparison.OrdinalIgnoreCase))
                            {
                                slicerIndex = i;
                                break;
                            }
                        }

                        // If found, remove it; otherwise log that it was not found
                        if (slicerIndex >= 0)
                        {
                            // Before removal, optionally remove any pivot connections to avoid dangling references
                            // This is defensive; if the slicer is linked to pivot tables, we detach it first.
                            try
                            {
                                Slicer slicerToRemove = slicers[slicerIndex];
                                // Detach from all connected pivot tables
                                // The Slicer class does not expose a collection of connected pivots,
                                // but calling RemovePivotConnection for each known pivot is safe.
                                // We'll iterate through all pivot tables in the workbook.
                                foreach (Worksheet ws in workbook.Worksheets)
                                {
                                    foreach (PivotTable pt in ws.PivotTables)
                                    {
                                        try
                                        {
                                            slicerToRemove.RemovePivotConnection(pt);
                                        }
                                        catch
                                        {
                                            // Ignore if the slicer is not connected to this pivot table
                                        }
                                    }
                                }
                            }
                            catch (Exception exDetach)
                            {
                                Console.WriteLine($"Warning: Failed to detach pivot connections for slicer \"{slicerName}\" on sheet \"{sheet.Name}\": {exDetach.Message}");
                            }

                            // Remove the slicer from the collection
                            slicers.RemoveAt(slicerIndex);
                            Console.WriteLine($"Removed slicer \"{slicerName}\" from worksheet \"{sheet.Name}\".");
                        }
                        else
                        {
                            Console.WriteLine($"Slicer \"{slicerName}\" not found on worksheet \"{sheet.Name}\".");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }
    }
}
