using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace DeleteSlicerByName
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook path (replace with your actual file)
            string inputPath = "input.xlsx";
            // Desired slicer name to delete
            string slicerNameToDelete = "MySlicer";
            // Output workbook path
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                bool slicerFound = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the slicer collection for the current worksheet
                    SlicerCollection slicers = sheet.Slicers;

                    // Iterate backwards so removal does not affect the index order
                    for (int i = slicers.Count - 1; i >= 0; i--)
                    {
                        Slicer slicer = slicers[i];
                        if (string.Equals(slicer.Name, slicerNameToDelete, StringComparison.OrdinalIgnoreCase))
                        {
                            // Remove the slicer from the collection
                            slicers.RemoveAt(i);
                            slicerFound = true;
                            Console.WriteLine($"Slicer \"{slicerNameToDelete}\" removed from worksheet \"{sheet.Name}\".");
                        }
                    }
                }

                if (!slicerFound)
                {
                    Console.WriteLine($"Slicer \"{slicerNameToDelete}\" was not found in the workbook.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}