// Title: How to remove a specific named slicer from an XLSX workbook with Aspose.Cells for .NET and save the changes
// Common Searches: Aspose.Cells C# remove slicer by name from Excel workbook | delete a specific slicer in an XLSX file using Aspose.Cells .NET | programmatically find and remove slicer in Excel worksheet with Aspose.Cells | C# code to remove slicer and save workbook as XLSX using Aspose.Cells | iterate worksheets to locate and delete slicer in Aspose.Cells example
// Tags: Aspose.Cells slicer removal C# | delete named slicer Excel workbook | slicer collection API Aspose.Cells | save modified workbook as XLSX Aspose.Cells | worksheet iteration for slicer lookup

using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace RemoveSlicerDemo
{
    // Loads an XLSX workbook, iterates through all worksheets to locate a slicer named "MySlicer", removes it from the worksheet's slicer collection, and saves the updated workbook as a new XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Name of the slicer to remove
            const string slicerNameToRemove = "MySlicer";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from '{inputPath}'.");

                bool slicerFound = false;

                // Iterate through all worksheets to locate the slicer
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    SlicerCollection slicers = sheet.Slicers;

                    // Iterate backwards so that removal does not affect the loop index
                    for (int i = slicers.Count - 1; i >= 0; i--)
                    {
                        Slicer slicer = slicers[i];

                        // The Slicer class exposes a Name property
                        if (string.Equals(slicer.Name, slicerNameToRemove, StringComparison.OrdinalIgnoreCase))
                        {
                            slicers.RemoveAt(i);
                            Console.WriteLine($"Removed slicer '{slicerNameToRemove}' from worksheet '{sheet.Name}'.");
                            slicerFound = true;
                            // If you expect only one slicer with this name, you can break out of both loops
                            break;
                        }
                    }

                    if (slicerFound)
                        break;
                }

                if (!slicerFound)
                {
                    Console.WriteLine($"Slicer named '{slicerNameToRemove}' was not found in the workbook.");
                }

                // Save the modified workbook as XLSX
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
