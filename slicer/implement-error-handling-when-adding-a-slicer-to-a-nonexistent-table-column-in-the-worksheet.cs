// Title: C# – Using Aspose.Cells to catch exceptions when adding a slicer to a non‑existent table column
// Common Searches: Aspose.Cells C# catch exception for slicer with invalid table column | how to handle out of range column index when adding slicer in Aspose.Cells | validate slicer column before creating it with Aspose.Cells C# | error message when adding slicer to non‑existent column in Aspose.Cells workbook | example of try‑catch around worksheet.Slicers.Add for invalid column index
// Tags: aspocells slicer invalid column index handling | c# aspocells add slicer exception | aspocells worksheet slicer error handling | c# validate table column before slicer creation | aspocells workbook slicer out of range column

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

namespace SlicerErrorHandlingDemo
{
    // The example creates a workbook with a sample table, attempts to add a slicer using an out‑of‑range column index inside a try‑catch block, logs the caught exception, adds a valid slicer for comparison, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            const string outputPath = "SlicerErrorHandlingDemo.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for a table (2 columns: Category and Value)
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["A4"].PutValue("A");
            worksheet.Cells["B4"].PutValue(30);

            // Add a table that covers the data range A1:B4
            int tableIndex = worksheet.ListObjects.Add(0, 0, 3, 1, true);
            ListObject table = worksheet.ListObjects[tableIndex];

            // Display table information (Name property may not be available in some versions)
            Console.WriteLine($"Table created with {table.ListColumns.Count} columns.");

            // Attempt to add a slicer for a column that does NOT exist (e.g., column index 5)
            try
            {
                // This overload expects the column index within the table (0‑based).
                // The table only has columns 0 and 1, so index 5 is invalid.
                int invalidColumnIndex = 5;
                // Position the slicer at cell D3 (row 2, column 3 in zero‑based indices)
                int slicerIndex = worksheet.Slicers.Add(table, invalidColumnIndex, "D3");
                Slicer slicer = worksheet.Slicers[slicerIndex];

                // If the above line does not throw, inform the user
                Console.WriteLine($"Slicer added successfully with index {slicerIndex} (unexpected).");
            }
            catch (Exception ex)
            {
                // Capture and display a clear error message.
                Console.WriteLine("Error while adding slicer:");
                Console.WriteLine($"Message: {ex.Message}");
                Console.WriteLine("The requested column does not exist in the table. No slicer was added.");
            }

            // For comparison, add a valid slicer on the first column (Category)
            try
            {
                int validSlicerIndex = worksheet.Slicers.Add(table, table.ListColumns[0], "E3");
                Slicer validSlicer = worksheet.Slicers[validSlicerIndex];
                Console.WriteLine($"Valid slicer added at cell E3 with index {validSlicerIndex}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error while adding a valid slicer:");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to save the workbook:");
                Console.WriteLine($"Message: {ex.Message}");
            }
        }
    }
}
