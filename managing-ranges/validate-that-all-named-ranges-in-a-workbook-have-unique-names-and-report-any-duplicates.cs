// Title: Detect duplicate named ranges in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to find duplicate named ranges in an Excel file with Aspose.Cells C# | Aspose.Cells C# check for repeated named range names | list all named ranges and identify duplicates using Aspose.Cells .NET | validate that named ranges are unique in a workbook with Aspose.Cells API
// Tags: duplicate named range detection Aspose.Cells | named range uniqueness validation .NET | Aspose.Cells GetNamedRanges duplicate check | case-insensitive named range comparison C# | Excel named range validation using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

// Alias to avoid conflict with System.Range (C# 8.0)
using AsposeRange = Aspose.Cells.Range;

// The example loads an Excel workbook with Aspose.Cells, retrieves all defined named ranges via GetNamedRanges, counts each name case‑insensitively while skipping empty entries, identifies any names that occur more than once, and prints either a success message or a list of duplicate named range names.
class Program
{
    static void Main(string[] args)
    {
        // Expect the first argument to be the path of the workbook to validate.
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <path-to-workbook>");
            return;
        }

        string workbookPath = args[0];

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: File not found at '{workbookPath}'.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            // Retrieve all named ranges that have a direct Range object representation.
            AsposeRange[] namedRanges = workbook.Worksheets.GetNamedRanges();

            if (namedRanges == null || namedRanges.Length == 0)
            {
                Console.WriteLine("No named ranges were found in the workbook.");
                return;
            }

            // Count occurrences of each name (case‑insensitive).
            var nameCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (AsposeRange range in namedRanges)
            {
                // Some Range objects may have an empty Name; skip them.
                if (string.IsNullOrWhiteSpace(range.Name))
                    continue;

                if (nameCounts.ContainsKey(range.Name))
                    nameCounts[range.Name]++;
                else
                    nameCounts[range.Name] = 1;
            }

            // Identify duplicates.
            var duplicateNames = new List<string>();
            foreach (var kvp in nameCounts)
            {
                if (kvp.Value > 1)
                    duplicateNames.Add(kvp.Key);
            }

            // Report results.
            if (duplicateNames.Count == 0)
            {
                Console.WriteLine("All named ranges have unique names.");
            }
            else
            {
                Console.WriteLine("Duplicate named ranges detected:");
                foreach (string dup in duplicateNames)
                {
                    Console.WriteLine($"- {dup}");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}
