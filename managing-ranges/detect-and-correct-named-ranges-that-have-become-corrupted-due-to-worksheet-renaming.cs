// Title: Detect and repair corrupted named ranges after worksheet renaming with Aspose.Cells for .NET
// Common Searches: C# code to find named ranges that reference missing worksheets using Aspose.Cells | how to update RefersTo formulas of Excel named ranges after sheet name changes in Aspose.Cells | repair broken named ranges in a workbook by applying a sheet rename map with Aspose.Cells .NET
// Tags: named range RefersTo correction Aspose.Cells | worksheet rename mapping for Excel named ranges C# | detect corrupted named ranges Aspose.Cells | repair broken named range references .NET | update Excel named range sheet reference programmatically

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace NamedRangeRepair
{
    // This C# console app loads an Excel workbook via Aspose.Cells, optionally reads a CSV mapping of old to new worksheet names, iterates over all workbook‑level named ranges, extracts the sheet part from each RefersTo formula, flags ranges that point to non‑existent sheets, and repairs them by substituting the correct sheet name from the mapping while preserving original quoting. It also updates ranges that match a rename map even if they are not broken, logs the actions, and saves the corrected workbook with a '_fixed' suffix.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Missing required argument <workbookPath>.");
                Console.WriteLine("Usage: NamedRangeRepair.exe <workbookPath> [mappingFilePath]");
                return;
            }

            string workbookPath = args[0];
            string mappingPath = args.Length >= 2 ? args[1] : null;

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Build sheet rename mapping if a mapping file is supplied
            Dictionary<string, string> renameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (!string.IsNullOrEmpty(mappingPath))
            {
                if (!File.Exists(mappingPath))
                {
                    Console.WriteLine($"Warning: Mapping file not found at '{mappingPath}'. Proceeding without a mapping.");
                }
                else
                {
                    try
                    {
                        foreach (var line in File.ReadAllLines(mappingPath))
                        {
                            if (string.IsNullOrWhiteSpace(line)) continue;
                            var parts = line.Split(new[] { ',' }, 2);
                            if (parts.Length != 2)
                            {
                                Console.WriteLine($"Skipping invalid mapping line: '{line}'");
                                continue;
                            }
                            string oldName = parts[0].Trim();
                            string newName = parts[1].Trim();
                            if (!renameMap.ContainsKey(oldName))
                            {
                                renameMap.Add(oldName, newName);
                                Console.WriteLine($"Mapping added: '{oldName}' => '{newName}'");
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error reading mapping file: {ex.Message}");
                        return;
                    }
                }
            }

            // Helper to check if a sheet exists
            bool SheetExists(string sheetName)
            {
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (string.Equals(ws.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                        return true;
                }
                return false;
            }

            // Process all named ranges (both workbook‑level and worksheet‑level)
            int totalNames = workbook.Worksheets.Names.Count;
            Console.WriteLine($"Total named ranges to inspect: {totalNames}");

            int correctedCount = 0;
            int corruptedCount = 0;

            for (int i = 0; i < totalNames; i++)
            {
                Name namedRange = workbook.Worksheets.Names[i];
                string originalRef = namedRange.RefersTo; // e.g. =Sheet1!$A$1:$B$5 or ='My Sheet'!$A$1

                // Extract the sheet part before the first '!' character
                string sheetPart = null;
                int exclPos = originalRef.IndexOf('!');
                if (exclPos > 0)
                {
                    sheetPart = originalRef.Substring(0, exclPos);
                    // Remove leading '=' if present
                    if (sheetPart.StartsWith("="))
                        sheetPart = sheetPart.Substring(1);
                    // Trim surrounding single quotes
                    sheetPart = sheetPart.Trim('\'');
                }

                bool isCorrupted = false;
                string correctedRef = originalRef;

                if (sheetPart != null && !SheetExists(sheetPart))
                {
                    isCorrupted = true;
                    corruptedCount++;

                    // Try to repair using the rename map
                    if (renameMap.TryGetValue(sheetPart, out string newSheetName))
                    {
                        // Preserve original quoting style
                        string quotedNewSheet = originalRef.Contains("'") ? $"'{newSheetName}'" : newSheetName;
                        correctedRef = $"={quotedNewSheet}{originalRef.Substring(exclPos)}";
                        namedRange.RefersTo = correctedRef;
                        correctedCount++;
                        Console.WriteLine($"[Repaired] Name: '{namedRange.Text}' | Old Ref: {originalRef} | New Ref: {correctedRef}");
                    }
                    else
                    {
                        Console.WriteLine($"[Corrupted] Name: '{namedRange.Text}' references missing sheet '{sheetPart}'. No mapping supplied.");
                    }
                }
                else
                {
                    // Not corrupted – optionally still apply mapping if the sheet name matches a key
                    if (sheetPart != null && renameMap.TryGetValue(sheetPart, out string newSheetName))
                    {
                        string quotedNewSheet = originalRef.Contains("'") ? $"'{newSheetName}'" : newSheetName;
                        correctedRef = $"={quotedNewSheet}{originalRef.Substring(exclPos)}";
                        if (!string.Equals(correctedRef, originalRef, StringComparison.Ordinal))
                        {
                            namedRange.RefersTo = correctedRef;
                            correctedCount++;
                            Console.WriteLine($"[Updated] Name: '{namedRange.Text}' | Old Ref: {originalRef} | New Ref: {correctedRef}");
                        }
                    }
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Inspection complete. Corrupted ranges detected: {corruptedCount}");
            Console.WriteLine($"Ranges corrected/updated: {correctedCount}");

            // Save the workbook if any changes were made
            if (correctedCount > 0)
            {
                string directory = Path.GetDirectoryName(workbookPath);
                string filenameWithoutExt = Path.GetFileNameWithoutExtension(workbookPath);
                string extension = Path.GetExtension(workbookPath);
                string fixedPath = Path.Combine(directory, $"{filenameWithoutExt}_fixed{extension}");

                try
                {
                    workbook.Save(fixedPath);
                    Console.WriteLine($"Fixed workbook saved to: {fixedPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving fixed workbook: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("No changes were made; original workbook remains unchanged.");
            }
        }
    }
}
