using System;
using System.IO;
using Aspose.Cells;

namespace SlicerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file that contains slicers.
            // Ensure that this file exists in the same directory as the executable
            // or provide a full path to an existing workbook.
            string inputFile = "SampleWithSlicers.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" was not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Choose the worksheet you want to inspect (first worksheet).
                Worksheet worksheet = workbook.Worksheets[0];

                // Use reflection to access the Slicers collection.
                // This avoids compile‑time dependency on SlicerCollection/Slicer types,
                // which may not be present in older Aspose.Cells versions.
                var slicersProp = worksheet.GetType().GetProperty("Slicers");
                if (slicersProp == null)
                {
                    Console.WriteLine("The loaded Aspose.Cells version does not support slicers.");
                    return;
                }

                var slicersObj = slicersProp.GetValue(worksheet);
                if (slicersObj == null)
                {
                    Console.WriteLine($"No slicers were found on worksheet \"{worksheet.Name}\".");
                    return;
                }

                // Get the Count property of the collection.
                var countProp = slicersObj.GetType().GetProperty("Count");
                int slicerCount = (int)countProp.GetValue(slicersObj);

                if (slicerCount == 0)
                {
                    Console.WriteLine($"No slicers were found on worksheet \"{worksheet.Name}\".");
                }
                else
                {
                    Console.WriteLine($"Found {slicerCount} slicer(s) on worksheet \"{worksheet.Name}\":");

                    // The collection provides an indexer named "Item".
                    var getItemMethod = slicersObj.GetType().GetMethod("get_Item");
                    for (int i = 0; i < slicerCount; i++)
                    {
                        // Retrieve the slicer object at the current index.
                        var slicerObj = getItemMethod.Invoke(slicersObj, new object[] { i });

                        // Get the Name property of the slicer.
                        var nameProp = slicerObj.GetType().GetProperty("Name");
                        string slicerName = nameProp?.GetValue(slicerObj) as string ?? "<Unnamed>";

                        Console.WriteLine($"  Slicer {i + 1}: Name = \"{slicerName}\"");
                    }
                }
            }
            catch (Exception ex)
            {
                // Log any unexpected errors (e.g., file not found, invalid format, etc.).
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}