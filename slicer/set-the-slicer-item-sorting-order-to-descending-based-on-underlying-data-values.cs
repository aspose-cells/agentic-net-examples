using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;   // Namespace containing slicer related classes

namespace SlicerSortingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (must contain at least one slicer)
            const string inputPath = "input.xlsx";
            // Path where the modified workbook will be saved
            const string outputPath = "output_sorted_slicer.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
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

            // Assume the slicer we want to modify is on the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Verify that the worksheet actually contains slicers
            if (worksheet.Slicers == null || worksheet.Slicers.Count == 0)
            {
                Console.WriteLine("No slicers found on the first worksheet.");
                return;
            }

            // Work with the first slicer in the collection
            Slicer slicer = worksheet.Slicers[0];

            // The SlicerCache holds information for the slicer items
            SlicerCache cache = slicer.SlicerCache;

            try
            {
                // NOTE: Aspose.Cells does not provide a direct API to sort slicer items by value.
                // If such functionality is required, it must be implemented manually by
                // reordering the underlying data source or recreating the slicer.
                // The following placeholder demonstrates where sorting logic would be placed.
                Console.WriteLine("Sorting slicer items by value is not directly supported by the current API.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to process slicer items: {ex.Message}");
                return;
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}