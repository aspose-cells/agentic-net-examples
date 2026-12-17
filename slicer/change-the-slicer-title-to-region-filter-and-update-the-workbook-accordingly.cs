// Title: Update all slicer captions to "Region Filter" in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change slicer caption to custom text | programmatically set slicer title in an Excel file with Aspose.Cells | iterate through worksheets and update slicer caption using Aspose.Cells .NET | how to rename slicer caption in an existing .xlsx using Aspose.Cells | Aspose.Cells example for updating slicer captions in .NET
// Tags: Aspose.Cells slicer caption update | C# modify Excel slicer title | Aspose.Cells iterate worksheets slicer | save workbook after slicer modification | exception handling Aspose.Cells slicer

using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;

namespace SlicerTitleUpdater
{
    // The sample loads an existing .xlsx file, loops through each worksheet, accesses each Slicer object via the SlicerCollection, sets the Caption property to "Region Filter", tracks whether any slicer was updated, saves the workbook to a new file, and includes basic exception handling to report errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook that contains the slicer.
                Workbook workbook = new Workbook(inputPath);

                // Flag to indicate whether a slicer was found and updated.
                bool slicerUpdated = false;

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Slicers collection holds all slicer objects on the worksheet.
                    SlicerCollection slicers = sheet.Slicers;

                    // If there are no slicers on this sheet, continue to the next one.
                    if (slicers == null || slicers.Count == 0)
                        continue;

                    // Update each slicer found. If you need to target a specific slicer,
                    // you can check slicer.Name or other identifying properties.
                    foreach (Slicer slicer in slicers)
                    {
                        // Set the slicer caption (title) to the required value.
                        slicer.Caption = "Region Filter";

                        // Optionally, you can also update the name of the slicer object itself.
                        // slicer.Name = "RegionFilterSlicer";

                        slicerUpdated = true;
                    }
                }

                if (!slicerUpdated)
                {
                    Console.WriteLine("No slicer objects were found in the workbook.");
                }
                else
                {
                    // Save the modified workbook.
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred while updating the slicer title:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
