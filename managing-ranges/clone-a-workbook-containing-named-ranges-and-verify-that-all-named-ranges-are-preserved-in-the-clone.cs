// Title: Clone an Excel workbook and ensure worksheet‑scoped and global named ranges are retained using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy workbook while preserving named ranges | how to verify named ranges after cloning an Excel file with Aspose.Cells | C# compare original and cloned workbook named ranges using Aspose.Cells | preserve global and worksheet scoped named ranges when duplicating a workbook in .NET | Aspose.Cells GetNamedRanges after Workbook.Copy example
// Tags: Workbook.Copy with named range retention Aspose.Cells | GetNamedRanges validation after deep copy | worksheet scoped named range cloning .NET | global name range duplication check Aspose.Cells | compare original and cloned range addresses C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

// The sample creates an Excel workbook, defines both worksheet‑scoped and workbook‑level named ranges, then deep‑copies the workbook using Workbook.Copy. It retrieves all named ranges from the original and the clone via Worksheets.GetNamedRanges, builds a lookup for the cloned ranges, and verifies that each original named range exists in the clone with the same address, reporting success or failure.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create the original workbook and add some named ranges.
            // ------------------------------------------------------------
            Workbook original = new Workbook();
            Worksheet ws = original.Worksheets[0];
            ws.Name = "DataSheet";

            // Populate sample data.
            ws.Cells["A1"].PutValue("Header1");
            ws.Cells["B1"].PutValue("Header2");
            ws.Cells["A2"].PutValue(10);
            ws.Cells["B2"].PutValue(20);
            ws.Cells["A3"].PutValue(30);
            ws.Cells["B3"].PutValue(40);

            // Create worksheet‑scoped named ranges.
            ws.Cells.CreateRange("A1:B1").Name = "HeaderRange";
            ws.Cells.CreateRange("A2:B3").Name = "DataRange";

            // Create a workbook‑level (global) named range.
            int globalIdx = original.Worksheets.Names.Add("GlobalRange");
            Name globalName = original.Worksheets.Names[globalIdx];
            globalName.RefersTo = "=DataSheet!$A$2:$B$2";

            // Save the original workbook for visual verification (optional).
            const string originalPath = "OriginalWorkbook.xlsx";
            original.Save(originalPath, SaveFormat.Xlsx);
            Console.WriteLine($"Original workbook saved to '{originalPath}'.");

            // ------------------------------------------------------------
            // 2. Clone the workbook.
            // ------------------------------------------------------------
            Workbook clone = new Workbook();
            clone.Copy(original); // Deep copy of the original workbook.

            // Save the cloned workbook (optional).
            const string clonePath = "ClonedWorkbook.xlsx";
            clone.Save(clonePath, SaveFormat.Xlsx);
            Console.WriteLine($"Cloned workbook saved to '{clonePath}'.");

            // ------------------------------------------------------------
            // 3. Retrieve named ranges from both workbooks.
            // ------------------------------------------------------------
            Aspose.Cells.Range[] originalRanges = original.Worksheets.GetNamedRanges();
            Aspose.Cells.Range[] cloneRanges = clone.Worksheets.GetNamedRanges();

            // Build a lookup dictionary for the clone's named ranges.
            var cloneLookup = new Dictionary<string, Aspose.Cells.Range>(StringComparer.OrdinalIgnoreCase);
            if (cloneRanges != null)
            {
                foreach (Aspose.Cells.Range r in cloneRanges)
                {
                    cloneLookup[r.Name] = r;
                }
            }

            // ------------------------------------------------------------
            // 4. Verify that every original named range exists in the clone
            //    and that its address matches.
            // ------------------------------------------------------------
            bool allPreserved = true;

            if (originalRanges == null || originalRanges.Length == 0)
            {
                Console.WriteLine("No named ranges were defined in the original workbook.");
            }
            else
            {
                foreach (Aspose.Cells.Range origRange in originalRanges)
                {
                    if (cloneLookup.TryGetValue(origRange.Name, out Aspose.Cells.Range clonedRange))
                    {
                        bool addressMatches = string.Equals(
                            origRange.Address,
                            clonedRange.Address,
                            StringComparison.OrdinalIgnoreCase);

                        Console.WriteLine($"Named range '{origRange.Name}' found in clone. " +
                                          $"Original address: {origRange.Address}, " +
                                          $"Clone address: {clonedRange.Address}. " +
                                          $"Match: {addressMatches}");

                        if (!addressMatches)
                            allPreserved = false;
                    }
                    else
                    {
                        Console.WriteLine($"Named range '{origRange.Name}' NOT found in the cloned workbook.");
                        allPreserved = false;
                    }
                }
            }

            // ------------------------------------------------------------
            // 5. Report the overall result.
            // ------------------------------------------------------------
            Console.WriteLine(allPreserved
                ? "SUCCESS: All named ranges were preserved in the cloned workbook."
                : "FAILURE: One or more named ranges are missing or have different addresses in the clone.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
