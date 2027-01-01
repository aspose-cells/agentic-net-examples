using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace WorkbookTabIdValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Input workbook file path (e.g., "input.xlsx")
        ///   2. Output workbook file path (e.g., "output.xlsx")
        /// </summary>
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: WorkbookTabIdValidator <inputFilePath> <outputFilePath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully. Worksheets count: {workbook.Worksheets.Count}");

                // ------------------------------------------------------------
                // Example modification section.
                // Here we demonstrate a modification that could potentially
                // create duplicate TabId values. In a real scenario replace
                // this block with the actual business logic that modifies
                // the workbook.
                // ------------------------------------------------------------
                if (workbook.Worksheets.Count >= 2)
                {
                    // Force a duplicate TabId for demonstration:
                    // Set TabId of the first two worksheets to the same value.
                    int duplicateId = 12345;
                    workbook.Worksheets[0].TabId = duplicateId;
                    workbook.Worksheets[1].TabId = duplicateId;
                    Console.WriteLine($"Modified TabId of worksheet \"{workbook.Worksheets[0].Name}\" and \"{workbook.Worksheets[1].Name}\" to {duplicateId} (duplicate).");
                }
                else
                {
                    // If there is only one sheet, just change its TabId to a unique value.
                    workbook.Worksheets[0].TabId = 9999;
                    Console.WriteLine($"Modified TabId of worksheet \"{workbook.Worksheets[0].Name}\" to 9999.");
                }

                // ------------------------------------------------------------
                // Validation: ensure no duplicate TabId exists across worksheets.
                // ------------------------------------------------------------
                if (HasDuplicateTabIds(workbook, out List<int> duplicateIds))
                {
                    Console.WriteLine("Error: Duplicate TabId values detected. The workbook will NOT be saved.");
                    Console.WriteLine("Duplicate TabId(s): " + string.Join(", ", duplicateIds));
                    // Optionally, you could throw an exception here or log to a file.
                    return;
                }

                // No duplicates – proceed to save
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Checks whether any worksheets in the given workbook share the same TabId.
        /// </summary>
        /// <param name="workbook">The workbook to inspect.</param>
        /// <param name="duplicateIds">
        /// Output list containing the TabId values that appear more than once.
        /// </param>
        /// <returns>True if duplicates exist; otherwise false.</returns>
        private static bool HasDuplicateTabIds(Workbook workbook, out List<int> duplicateIds)
        {
            var seen = new HashSet<int>();
            var duplicates = new HashSet<int>();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                int tabId = sheet.TabId;

                // TabId can be zero (default) – treat it like any other integer.
                if (!seen.Add(tabId))
                {
                    // Already existed, record as duplicate
                    duplicates.Add(tabId);
                }
            }

            duplicateIds = new List<int>(duplicates);
            return duplicateIds.Count > 0;
        }
    }
}