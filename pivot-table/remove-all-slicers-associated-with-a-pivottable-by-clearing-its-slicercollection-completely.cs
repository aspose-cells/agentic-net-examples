// Title: Clear all slicers from a worksheet to detach them from a PivotTable using Aspose.Cells for .NET
// Common Searches: how to remove every slicer linked to a pivot table with Aspose.Cells C# | Aspose.Cells clear slicer collection on a worksheet | delete all Excel slicers programmatically using Aspose.Cells .NET | C# code to clear worksheet slicers after loading a workbook with Aspose.Cells | remove pivot table slicers without deleting the pivot table Aspose.Cells
// Tags: Aspose.Cells worksheet slicer removal | C# clear all slicers Aspose.Cells | pivot table slicer cleanup .NET | Excel slicer collection clear using Aspose | Aspose.Cells delete slicers programmatically

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

// The example loads an Excel workbook, checks the first worksheet for a PivotTable, accesses the worksheet's SlicerCollection, clears it to remove all slicers (including those linked to the PivotTable), and saves the modified workbook to a new file.
class Program
{
    static void Main(string[] args)
    {
        // Default file names – can be overridden via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        if (args.Length > 0)
            inputPath = args[0];
        if (args.Length > 1)
            outputPath = args[1];

        // Verify that the input workbook exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found – \"{inputPath}\"");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Assume the first worksheet contains the PivotTable we want to process
            Worksheet worksheet = workbook.Worksheets[0];

            // Check for the presence of PivotTables
            if (worksheet.PivotTables.Count == 0)
            {
                Console.WriteLine("No PivotTable objects were found on the first worksheet.");
            }
            else
            {
                // Retrieve the first PivotTable (you can adjust the index as needed)
                PivotTable pivot = worksheet.PivotTables[0];
                Console.WriteLine($"PivotTable found – Name: \"{pivot.Name}\"");

                // Access the slicer collection for the worksheet
                SlicerCollection slicers = worksheet.Slicers;

                // Report how many slicers are currently associated with the worksheet
                int slicerCount = slicers.Count;
                Console.WriteLine($"Slicer count before clearing: {slicerCount}");

                // Clear the entire slicer collection – this removes all slicers,
                // including those linked to the selected PivotTable
                slicers.Clear();

                Console.WriteLine($"All slicers cleared. Slicer count after clearing: {slicers.Count}");
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}
