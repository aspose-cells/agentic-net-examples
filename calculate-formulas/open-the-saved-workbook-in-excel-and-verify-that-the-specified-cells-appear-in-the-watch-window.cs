using System;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the workbook file
        const string filePath = "WatchDemo.xlsx";

        // Expected cells to be watched
        var expectedWatches = new List<string> { "B2", "C3", "D4" };

        try
        {
            // -------------------------------------------------
            // Step 1: Create a workbook and add cell watches
            // -------------------------------------------------
            var workbook = new Workbook();
            var sheet = workbook.Worksheets[0];

            // Populate some sample data
            sheet.Cells["B2"].PutValue("First watch");
            sheet.Cells["C3"].PutValue(123);
            sheet.Cells["D4"].PutValue(DateTime.Now);

            // Add watches for the specified cells
            foreach (var cellName in expectedWatches)
            {
                int index = sheet.CellWatches.Add(cellName);
                // Optionally retrieve the watch to ensure it was added
                var watch = sheet.CellWatches[index];
                Console.WriteLine($"Added watch: Index={index}, Cell={watch.CellName}");
            }

            // Save the workbook
            workbook.Save(filePath);
            Console.WriteLine($"Workbook saved to '{filePath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during workbook creation: {ex.Message}");
            Environment.Exit(1);
        }

        try
        {
            // -------------------------------------------------
            // Step 2: Open the saved workbook and verify watches
            // -------------------------------------------------
            var loadedWorkbook = new Workbook(filePath);
            var loadedSheet = loadedWorkbook.Worksheets[0];
            var watchesCollection = loadedSheet.CellWatches;

            // Collect actual watched cell names
            var actualWatches = new List<string>();
            for (int i = 0; i < watchesCollection.Count; i++)
            {
                var watch = watchesCollection[i];
                actualWatches.Add(watch.CellName);
                Console.WriteLine($"Found watch: Index={i}, Cell={watch.CellName}");
            }

            // Verify that all expected watches are present
            bool allPresent = true;
            foreach (var expected in expectedWatches)
            {
                if (!actualWatches.Contains(expected))
                {
                    Console.WriteLine($"ERROR: Expected watch '{expected}' not found.");
                    allPresent = false;
                }
            }

            // Verify that there are no unexpected watches
            foreach (var actual in actualWatches)
            {
                if (!expectedWatches.Contains(actual))
                {
                    Console.WriteLine($"ERROR: Unexpected watch found: '{actual}'.");
                    allPresent = false;
                }
            }

            if (allPresent && actualWatches.Count == expectedWatches.Count)
            {
                Console.WriteLine("SUCCESS: All specified cells appear in the Watch Window.");
            }
            else
            {
                Console.WriteLine("FAILURE: Watch Window verification did not match expectations.");
                Environment.Exit(1);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during verification: {ex.Message}");
            Environment.Exit(1);
        }
    }
}