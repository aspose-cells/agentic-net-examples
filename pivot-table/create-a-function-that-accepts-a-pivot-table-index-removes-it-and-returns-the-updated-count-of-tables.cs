// Title: C# method to delete a pivot table by index and obtain the remaining pivot table count with Aspose.Cells
// Common Searches: how to remove a pivot table at a specific index using Aspose.Cells in C# | C# Aspose.Cells delete pivot table and get updated count | remove pivot table by zero based index Aspose.Cells example | Aspose.Cells PivotTableCollection.RemoveAt return remaining tables | delete pivot table from first worksheet and save workbook Aspose.Cells | exception handling when removing pivot tables with Aspose.Cells C#
// Tags: Aspose.Cells PivotTableCollection.RemoveAt | C# delete pivot table Aspose.Cells | pivot table removal workbook save | update pivot table count after deletion | validate pivot index Aspose.Cells | exception handling Aspose.Cells workbook load

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotRemovalDemo
{
    // The example shows a C# function that loads an Excel workbook with Aspose.Cells, validates the file path, accesses the first worksheet, checks that a given zero‑based pivot table index exists, removes the pivot table using PivotTableCollection.RemoveAt, saves the workbook, and returns the new count of pivot tables on that sheet.
    class Program
    {
        /// <param name="workbookPath">Full path to the source workbook that contains pivot tables.</param>
        /// <param name="pivotIndex">Zero‑based index of the pivot table to remove.</param>
        /// <returns>The number of pivot tables remaining on the worksheet after removal.</returns>
        static int RemovePivotTable(string workbookPath, int pivotIndex)
        {
            // Validate input
            if (string.IsNullOrWhiteSpace(workbookPath))
                throw new ArgumentException("Workbook path must be a non‑empty string.", nameof(workbookPath));

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to load workbook from '{workbookPath}'.", ex);
            }

            // Ensure there is at least one worksheet
            if (workbook.Worksheets.Count == 0)
                throw new InvalidOperationException("The workbook does not contain any worksheets.");

            // Work with the first worksheet (you can adapt this to a specific sheet if needed)
            Worksheet worksheet = workbook.Worksheets[0];
            PivotTableCollection pivots = worksheet.PivotTables;

            // Check that the requested index exists
            if (pivotIndex < 0 || pivotIndex >= pivots.Count)
                throw new ArgumentOutOfRangeException(nameof(pivotIndex),
                    $"Pivot table index {pivotIndex} is out of range. Current count: {pivots.Count}.");

            // Remove the pivot table
            // PivotTableCollection implements RemoveAt(int) in Aspose.Cells
            pivots.RemoveAt(pivotIndex);

            // Optionally, save the modified workbook (overwrites the original)
            try
            {
                workbook.Save(workbookPath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to save workbook after removing pivot table.", ex);
            }

            // Return the updated count
            return pivots.Count;
        }

        static void Main(string[] args)
        {
            // Example usage:
            // Provide the path to an existing Excel file that contains at least one pivot table.
            // Adjust the path as necessary for your environment.
            string sourceFile = "PivotTableExample.xlsx";

            // The index of the pivot table we want to delete (zero‑based).
            int indexToRemove = 0;

            try
            {
                int remaining = RemovePivotTable(sourceFile, indexToRemove);
                Console.WriteLine($"Pivot table at index {indexToRemove} removed successfully.");
                Console.WriteLine($"Remaining pivot tables in the first worksheet: {remaining}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while removing the pivot table:");
                Console.WriteLine(ex.Message);
            }

            // Keep console window open when run from IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
