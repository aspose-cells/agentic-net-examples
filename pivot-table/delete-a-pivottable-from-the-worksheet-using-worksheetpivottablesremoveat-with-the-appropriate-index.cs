// Title: How to delete a pivot table from an Excel worksheet using Aspose.Cells PivotTables.RemoveAt in C#
// Common Searches: Aspose.Cells C# remove pivot table by index from worksheet | Delete first pivot table in an existing Excel file using Aspose.Cells | Remove a specific PivotTable from a workbook with Aspose.Cells .NET API | C# code to delete pivot tables from Excel using PivotTables.RemoveAt method | Programmatically delete a pivot table in Aspose.Cells
// Tags: Aspose.Cells PivotTables.RemoveAt usage | C# delete pivot table Excel | remove pivot table by index Aspose.Cells | programmatic pivot table removal .NET | Excel workbook pivot table deletion C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace DeletePivotTableDemo
{
    // The example loads an Excel workbook, accesses the first worksheet, checks for existing pivot tables, and removes the pivot table at index 0 using the PivotTables.RemoveAt method. The modified workbook is saved to a new file, with error handling for any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            // You can pass the source file path as the first argument; otherwise a default path is used.
            string sourcePath = args.Length > 0 ? args[0] : "PivotTableSource.xlsx";
            string destinationPath = "PivotTableDeleted.xlsx";

            try
            {
                // Load the workbook that contains at least one pivot table.
                Workbook workbook = new Workbook(sourcePath);

                // Access the first worksheet (adjust the index if needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the collection of pivot tables on this worksheet.
                PivotTableCollection pivots = worksheet.PivotTables;

                // Verify that there is at least one pivot table to delete.
                if (pivots.Count == 0)
                {
                    Console.WriteLine("No pivot tables were found on the worksheet. No action taken.");
                }
                else
                {
                    // Determine which pivot table to remove.
                    // For this example we delete the first pivot table (index 0).
                    int indexToRemove = 0;

                    // Optional: display the name of the pivot table that will be removed.
                    Console.WriteLine($"Removing pivot table \"{pivots[indexToRemove].Name}\" at index {indexToRemove}.");

                    // Remove the pivot table using the RemoveAt method.
                    pivots.RemoveAt(indexToRemove);

                    // Save the modified workbook.
                    workbook.Save(destinationPath);
                    Console.WriteLine($"Pivot table removed successfully. Modified file saved as \"{destinationPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
