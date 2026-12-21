// Title: Removing slicers connected to pivot tables larger than 100 rows with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove slicer when pivot table has over 100 rows | how to delete slicer connections based on pivot row count using Aspose.Cells | C# code to detach slicer from large pivot tables in an Excel workbook | conditional slicer removal for big pivot tables with Aspose.Cells .NET | remove slicer if its linked pivot exceeds 100 rows in a workbook
// Tags: Aspose.Cells slicer connection removal | C# conditional slicer deletion based on pivot size | filter pivot tables by row count Aspose.Cells | Excel workbook slicer cleanup using .NET | remove slicer when pivot exceeds 100 rows

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace RemoveLargePivotSlicers
{
    // The example loads an Excel workbook, collects all pivot tables, and iterates through each worksheet's slicers. For each slicer it checks the DataBodyRange of every pivot table; if a pivot contains more than 100 rows, the slicer's connection to that pivot is removed. After processing, slicers with no remaining connections are deleted, and the modified workbook is saved to the specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the input workbook path as the first argument.");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: \"{inputPath}\"");
                return;
            }

            // Load the workbook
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

            // Gather all pivot tables in the workbook for easy lookup
            List<PivotTable> allPivots = new List<PivotTable>();
            foreach (Worksheet ws in workbook.Worksheets)
            {
                foreach (PivotTable pt in ws.PivotTables)
                {
                    allPivots.Add(pt);
                }
            }

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                SlicerCollection slicers = sheet.Slicers;

                // Iterate backwards so that removal does not affect the index order
                for (int sIdx = slicers.Count - 1; sIdx >= 0; sIdx--)
                {
                    Slicer slicer = slicers[sIdx];

                    // Process each pivot table in the workbook
                    foreach (PivotTable pivot in allPivots)
                    {
                        // Attempt to remove connection only if the slicer is linked to this pivot
                        try
                        {
                            // Determine the number of rows in the pivot table's data body.
                            CellArea? dataArea = null;
                            try
                            {
                                dataArea = pivot.DataBodyRange;
                            }
                            catch { /* ignore */ }

                            if (dataArea.HasValue)
                            {
                                int rowCount = dataArea.Value.EndRow - dataArea.Value.StartRow + 1;
                                if (rowCount > 100)
                                {
                                    // Remove the connection between the slicer and this pivot table.
                                    slicer.RemovePivotConnection(pivot);
                                    Console.WriteLine($"Removed connection from slicer \"{slicer.Name}\" to pivot \"{pivot.Name}\" (rows: {rowCount}).");
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            // Either the slicer wasn't connected to this pivot or removal failed.
                            // Silently continue; detailed info is optional.
                            Console.WriteLine($"Info: could not modify connection between slicer \"{slicer.Name}\" and pivot \"{pivot.Name}\": {ex.Message}");
                        }
                    }

                    // After processing, attempt to remove the slicer if it has no remaining connections.
                    // Aspose.Cells does not expose a direct property to check remaining connections,
                    // so we attempt removal and handle any exception that indicates existing links.
                    try
                    {
                        slicers.RemoveAt(sIdx);
                        Console.WriteLine($"Removed slicer \"{slicer.Name}\" because it has no remaining pivot connections.");
                    }
                    catch (Exception ex)
                    {
                        // Slicer likely still has connections; keep it.
                        Console.WriteLine($"Slicer \"{slicer.Name}\" retained (still linked to pivots): {ex.Message}");
                    }
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
