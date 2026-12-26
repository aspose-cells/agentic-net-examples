using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace TabIdUpdater
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: TabIdUpdater <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                WorksheetCollection sheets = workbook.Worksheets;

                // Step 1: Verify current TabId uniqueness
                if (!AreTabIdsUnique(sheets, out var duplicateIds))
                {
                    Console.WriteLine("Duplicate TabId values detected before update:");
                    foreach (int dup in duplicateIds)
                    {
                        Console.WriteLine($"  Duplicate TabId: {dup}");
                    }
                    // Continue anyway – we will reassign sequential IDs
                }
                else
                {
                    Console.WriteLine("All existing TabId values are unique.");
                }

                // Step 2: Assign sequential TabId values starting from 1
                int nextId = 1;
                foreach (Worksheet sheet in sheets)
                {
                    sheet.TabId = nextId;
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" assigned TabId {nextId}");
                    nextId++;
                }

                // Step 3: Verify uniqueness after assignment
                if (!AreTabIdsUnique(sheets, out var postDupIds))
                {
                    // This should never happen because we just assigned sequential numbers
                    Console.WriteLine("Error: Duplicate TabId values detected after reassignment.");
                    foreach (int dup in postDupIds)
                    {
                        Console.WriteLine($"  Duplicate TabId: {dup}");
                    }
                    return;
                }
                else
                {
                    Console.WriteLine("All TabId values are now unique and sequential.");
                }

                // Step 4: Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Checks whether all worksheets in the collection have unique TabId values.
        /// </summary>
        /// <param name="sheets">The worksheet collection to examine.</param>
        /// <param name="duplicateIds">If duplicates are found, this list will contain the duplicated TabId values.</param>
        /// <returns>True if all TabIds are unique; otherwise false.</returns>
        private static bool AreTabIdsUnique(WorksheetCollection sheets, out List<int> duplicateIds)
        {
            var seen = new HashSet<int>();
            var duplicates = new HashSet<int>();
            foreach (Worksheet sheet in sheets)
            {
                int id = sheet.TabId;
                if (!seen.Add(id))
                {
                    duplicates.Add(id);
                }
            }
            duplicateIds = new List<int>(duplicates);
            return duplicateIds.Count == 0;
        }
    }
}