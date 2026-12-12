// Title: Remove underscore‑prefixed defined names when loading an Excel workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# filter out defined names that start with underscore during workbook load | how to exclude hidden named ranges (starting with _) when opening an Excel file using Aspose.Cells | C# remove defined names beginning with '_' after loading a workbook with Aspose.Cells | verify no underscore‑prefixed named ranges exist after loading an Excel workbook in Aspose.Cells | Aspose.Cells programmatically delete hidden names from a workbook
// Tags: underscore prefixed defined name removal | filter hidden named ranges Aspose.Cells | load workbook without hidden names | verify defined name cleanup | Aspose.Cells defined name filtering

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

// The example creates a workbook containing a visible defined name and a hidden name that starts with an underscore, loads the workbook, identifies and removes all defined names whose Text begins with "_", verifies that none remain, and saves the cleaned workbook to a new file.
class Program
{
    static void Main()
    {
        const string sourceFile = "DefinedNamesSample.xlsx";
        const string filteredFile = "DefinedNamesFiltered.xlsx";

        try
        {
            // ------------------------------------------------------------
            // Step 1: Ensure the source workbook exists with defined names
            // ------------------------------------------------------------
            if (!File.Exists(sourceFile))
            {
                var wb = new Workbook();
                var ws = wb.Worksheets[0];

                // Add some data to reference in defined names
                ws.Cells["A1"].PutValue(10);
                ws.Cells["B1"].PutValue(20);

                // Define a visible name
                int visibleIdx = wb.Worksheets.Names.Add("VisibleName");
                Name visibleName = wb.Worksheets.Names[visibleIdx];
                visibleName.RefersTo = "=Sheet1!$A$1";

                // Define a hidden name (starts with "_")
                int hiddenIdx = wb.Worksheets.Names.Add("_HiddenName");
                Name hiddenName = wb.Worksheets.Names[hiddenIdx];
                hiddenName.RefersTo = "=Sheet1!$B$1";

                wb.Save(sourceFile);
                Console.WriteLine($"Created workbook '{sourceFile}' with defined names.");
            }
            else
            {
                Console.WriteLine($"Workbook '{sourceFile}' already exists.");
            }

            // ------------------------------------------------------------
            // Step 2: Load the workbook
            // ------------------------------------------------------------
            var loadedWorkbook = new Workbook(sourceFile);
            Console.WriteLine("Workbook loaded.");

            // ------------------------------------------------------------
            // Step 3: Remove defined names that start with "_"
            // ------------------------------------------------------------
            var namesToRemove = new List<int>();
            for (int i = 0; i < loadedWorkbook.Worksheets.Names.Count; i++)
            {
                Name name = loadedWorkbook.Worksheets.Names[i];
                if (name.Text.StartsWith("_"))
                {
                    namesToRemove.Add(i);
                    Console.WriteLine($"Scheduled removal of defined name: {name.Text}");
                }
            }

            // Remove in reverse order to keep indexes valid
            for (int i = namesToRemove.Count - 1; i >= 0; i--)
            {
                loadedWorkbook.Worksheets.Names.RemoveAt(namesToRemove[i]);
            }

            // ------------------------------------------------------------
            // Step 4: Verify that no defined name starts with "_" exists
            // ------------------------------------------------------------
            bool hiddenNameFound = false;
            foreach (Name name in loadedWorkbook.Worksheets.Names)
            {
                if (name.Text.StartsWith("_"))
                {
                    hiddenNameFound = true;
                    Console.WriteLine($"ERROR: Found unexpected defined name after filtering: {name.Text}");
                }
            }

            if (!hiddenNameFound)
            {
                Console.WriteLine("Verification passed: No defined names starting with '_' are present.");
            }
            else
            {
                Console.WriteLine("Verification failed: Some '_' prefixed defined names remain.");
            }

            // ------------------------------------------------------------
            // Optional: Save the filtered workbook to a new file
            // ------------------------------------------------------------
            loadedWorkbook.Save(filteredFile);
            Console.WriteLine($"Filtered workbook saved as '{filteredFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
