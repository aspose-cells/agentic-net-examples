// Title: Create an Excel workbook, add cell watches, save and reload to verify the watch window using Aspose.Cells for .NET (C#)
// Common Searches: how to add cell watches to an Excel file with Aspose.Cells C# | verify that cell watches persist after saving a workbook using Aspose.Cells | Aspose.Cells example for checking watch window entries after reopening a workbook | C# code to enumerate CellWatch objects from a loaded Excel workbook | save workbook with cell watches and read them back using Aspose.Cells .NET
// Tags: Aspose.Cells cell watch API | cell watch persistence .NET | retrieve CellWatch collection C# | watch window verification Aspose.Cells | save workbook with cell watches

using System;
using Aspose.Cells;

// The sample creates a new workbook, adds cell watches to cells B2 and C3, saves the file as WatchDemo.xlsx, reloads the workbook, iterates through the CellWatches collection to confirm the specified watches exist, and prints verification results.
class Program
{
    static void Main()
    {
        const string filePath = "WatchDemo.xlsx";

        try
        {
            // -------------------------------------------------
            // Step 1: Create a workbook and add cell watches
            // -------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B2"].PutValue("WatchMe");
            sheet.Cells["C3"].PutValue(12345);
            sheet.Cells["D4"].PutValue(DateTime.Now);

            // Add watches for B2 and C3
            int watchIndexB2 = sheet.CellWatches.Add("B2");
            int watchIndexC3 = sheet.CellWatches.Add("C3");

            // Optional: display added watch info
            Console.WriteLine($"Added watch for B2 at index {watchIndexB2}");
            Console.WriteLine($"Added watch for C3 at index {watchIndexC3}");

            // Save the workbook
            workbook.Save(filePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{filePath}'.");

            // -------------------------------------------------
            // Step 2: Re-open the workbook and verify watches
            // -------------------------------------------------
            Workbook loadedWorkbook = new Workbook(filePath);
            Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

            // Expected cell names
            string[] expectedWatches = { "B2", "C3" };
            bool allFound = true;

            foreach (string cellName in expectedWatches)
            {
                bool found = false;
                foreach (CellWatch watch in loadedSheet.CellWatches)
                {
                    if (string.Equals(watch.CellName, cellName, StringComparison.OrdinalIgnoreCase))
                    {
                        found = true;
                        Console.WriteLine($"Watch verified: {cellName} (Row={watch.Row}, Column={watch.Column})");
                        break;
                    }
                }

                if (!found)
                {
                    allFound = false;
                    Console.WriteLine($"ERROR: Watch for cell '{cellName}' NOT found.");
                }
            }

            if (allFound)
            {
                Console.WriteLine("All specified cells are present in the Watch Window.");
            }
            else
            {
                Console.WriteLine("One or more specified cells are missing from the Watch Window.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
