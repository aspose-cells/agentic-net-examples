using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace TabIdDuplicatePrevention
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook. Change as needed.
            const string workbookPath = "SampleWorkbook.xlsx";

            // Ensure Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;

            // Load existing workbook or create a new one.
            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                // Add a few worksheets with distinct TabIds for demonstration.
                workbook.Worksheets[0].Name = "SheetA";
                workbook.Worksheets[0].TabId = 101;

                Worksheet wsB = workbook.Worksheets.Add("SheetB");
                wsB.TabId = 102;

                Worksheet wsC = workbook.Worksheets.Add("SheetC");
                wsC.TabId = 103;

                Console.WriteLine("Created new workbook with three worksheets (TabIds 101‑103).");
            }

            // Display current TabIds.
            Console.WriteLine("\nCurrent worksheets and their TabIds:");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Console.WriteLine($"- {ws.Name} (Index: {ws.Index}, TabId: {ws.TabId})");
            }

            // Example: attempt to set a duplicate TabId.
            // In a real scenario you might get these values from UI/input.
            string targetSheetName = "SheetB";
            int desiredTabId = 101; // This value already exists on SheetA.

            Worksheet targetSheet = workbook.Worksheets[targetSheetName];
            if (targetSheet == null)
            {
                Console.WriteLine($"\nWorksheet \"{targetSheetName}\" not found.");
                return;
            }

            Console.WriteLine($"\nAttempting to set TabId {desiredTabId} on worksheet \"{targetSheetName}\"...");

            bool success = TrySetUniqueTabId(workbook, targetSheet, desiredTabId);
            if (success)
            {
                Console.WriteLine($"Successfully set TabId {desiredTabId} on \"{targetSheetName}\".");
            }
            else
            {
                Console.WriteLine($"Failed to set TabId {desiredTabId} because it is already used.");
                // Optionally assign the next free TabId automatically.
                int nextFreeId = GetNextAvailableTabId(workbook);
                Console.WriteLine($"Assigning next free TabId {nextFreeId} to \"{targetSheetName}\".");
                targetSheet.TabId = nextFreeId;
            }

            // Show final state.
            Console.WriteLine("\nFinal worksheets and their TabIds:");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Console.WriteLine($"- {ws.Name} (Index: {ws.Index}, TabId: {ws.TabId})");
            }

            // Save the workbook.
            try
            {
                workbook.Save(workbookPath);
                Console.WriteLine($"\nWorkbook saved to \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Checks whether the desired TabId is already used by another worksheet.
        /// If not, assigns it to the target worksheet and returns true.
        /// </summary>
        static bool TrySetUniqueTabId(Workbook workbook, Worksheet targetSheet, int newTabId)
        {
            // Gather all TabIds except the one belonging to the target sheet.
            HashSet<int> existingIds = new HashSet<int>();
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (ws != targetSheet)
                {
                    existingIds.Add(ws.TabId);
                }
            }

            // If the new TabId is already present, reject.
            if (existingIds.Contains(newTabId))
            {
                return false;
            }

            // Otherwise, assign it.
            targetSheet.TabId = newTabId;
            return true;
        }

        /// <summary>
        /// Returns the smallest positive integer that is not currently used as a TabId.
        /// </summary>
        static int GetNextAvailableTabId(Workbook workbook)
        {
            // Collect all used TabIds.
            HashSet<int> usedIds = new HashSet<int>();
            foreach (Worksheet ws in workbook.Worksheets)
            {
                usedIds.Add(ws.TabId);
            }

            // Start searching from 1 upwards.
            int candidate = 1;
            while (usedIds.Contains(candidate))
            {
                candidate++;
            }

            return candidate;
        }
    }
}