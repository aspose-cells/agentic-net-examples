// Title: How to verify that each worksheet retains a unique TabId after copying sheets with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# check for duplicate worksheet TabId after AddCopy | detect same TabId on copied worksheets using Aspose.Cells .NET | validate unique TabId values for worksheets after Worksheet.Copy | ensure worksheet identifiers stay distinct when cloning sheets in Aspose.Cells | C# code to list worksheet TabId and find duplicates in a workbook
// Tags: Aspose.Cells worksheet TabId uniqueness | AddCopy TabId handling Aspose.Cells | Worksheet.Copy unique TabId preservation | C# workbook validation unique identifiers | Aspose.Cells .NET worksheet identifier check | detect worksheet identifier collisions

using System;
using System.Collections.Generic;
using Aspose.Cells;

// The example creates a workbook with two original sheets, copies them using AddCopy and Worksheet.Copy, then iterates through all worksheets to collect their TabId values in a HashSet, flags any duplicates, outputs the validation result, and saves the workbook for manual inspection.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook with two original worksheets
            Workbook workbook = new Workbook();

            // First original worksheet
            Worksheet original1 = workbook.Worksheets[0];
            original1.Name = "Original1";
            original1.Cells["A1"].PutValue("Data in Original1");

            // Second original worksheet
            Worksheet original2 = workbook.Worksheets.Add("Original2");
            original2.Cells["A1"].PutValue("Data in Original2");

            // ----- Perform copy operations -----

            // 1. Copy using AddCopy (creates a new worksheet based on the source)
            // AddCopy expects the source sheet name, not the Worksheet object.
            int copyIndex1 = workbook.Worksheets.AddCopy(original1.Name);
            Worksheet copy1 = workbook.Worksheets[copyIndex1];
            copy1.Name = "CopyOfOriginal1";

            // 2. Copy using Worksheet.Copy (copies source into an existing empty worksheet)
            Worksheet emptySheet = workbook.Worksheets.Add("EmptyForCopy");
            original2.Copy(emptySheet);
            emptySheet.Name = "CopyOfOriginal2";

            // ----- Validation: each worksheet must retain a unique TabId -----
            HashSet<int> seenTabIds = new HashSet<int>();
            bool duplicateFound = false;

            Console.WriteLine("Worksheet TabId values after copy operations:");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                int tabId = ws.TabId;
                Console.WriteLine($"  Name: {ws.Name}, TabId: {tabId}");

                if (!seenTabIds.Add(tabId))
                {
                    duplicateFound = true;
                    Console.WriteLine($"  *** Duplicate TabId detected: {tabId} ***");
                }
            }

            if (duplicateFound)
            {
                Console.WriteLine("Validation FAILED: One or more worksheets share the same TabId.");
            }
            else
            {
                Console.WriteLine("Validation PASSED: All worksheets have unique TabId values.");
            }

            // Save the workbook for manual inspection (optional)
            string outputPath = "CopyValidationResult.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
