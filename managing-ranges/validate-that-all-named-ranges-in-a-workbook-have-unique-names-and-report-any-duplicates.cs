// Title: C# program to detect and report duplicate named ranges in an Excel workbook using Aspose.Cells
// Common Searches: C# Aspose.Cells find duplicate named ranges in an .xlsx file | how to list duplicate named ranges with Aspose.Cells for .NET | validate unique named ranges in Excel using Aspose.Cells API | generate report of duplicate named ranges in a C# workbook | Aspose.Cells GetNamedRanges duplicate name detection example | command line tool to check named range uniqueness in Excel
// Tags: Aspose.Cells named range conflict detection | C# GetNamedRanges uniqueness validation | Excel workbook named range duplicate analysis | case-insensitive named range grouping C# | command line named range validator Aspose

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

// Alias to avoid conflict with System.Range (C# 8.0 feature)
using AsposeRange = Aspose.Cells.Range;

// The example loads an Excel workbook with Aspose.Cells, retrieves all internal named ranges via Workbook.Worksheets.GetNamedRanges(), groups them case‑insensitively, identifies names that appear more than once, prints each duplicate name with its occurrence count and cell addresses, optionally writes the details to a report file, and returns a non‑zero exit code when duplicates are found.
class Program
{
    static void Main(string[] args)
    {
        // Validate command‑line arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [report.txt]");
            return;
        }

        string inputPath = args[0];
        string reportPath = args.Length > 1 ? args[1] : null;

        // Ensure the input workbook exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            Environment.ExitCode = -1;
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Retrieve all named ranges that refer to internal cells
            AsposeRange[] namedRanges = workbook.Worksheets.GetNamedRanges();

            if (namedRanges == null || namedRanges.Length == 0)
            {
                Console.WriteLine("No named ranges found in the workbook.");
                return;
            }

            // Group ranges by their name (case‑insensitive)
            var nameGroups = new Dictionary<string, List<AsposeRange>>(StringComparer.OrdinalIgnoreCase);
            foreach (AsposeRange range in namedRanges)
            {
                if (range == null) continue;

                string name = range.Name;
                if (!nameGroups.ContainsKey(name))
                {
                    nameGroups[name] = new List<AsposeRange>();
                }
                nameGroups[name].Add(range);
            }

            // Identify duplicate names
            var duplicateNames = new List<string>();
            foreach (var kvp in nameGroups)
            {
                if (kvp.Value.Count > 1)
                {
                    duplicateNames.Add(kvp.Key);
                }
            }

            if (duplicateNames.Count == 0)
            {
                Console.WriteLine("All named ranges have unique names.");
                return;
            }

            // Report duplicates to console
            Console.WriteLine("Duplicate named ranges detected:");
            foreach (string dupName in duplicateNames)
            {
                List<AsposeRange> ranges = nameGroups[dupName];
                Console.WriteLine($"Name: \"{dupName}\" appears {ranges.Count} times.");
                foreach (AsposeRange r in ranges)
                {
                    Console.WriteLine($"  Address: {r.Address}");
                }
            }

            // Optionally write a report file
            if (!string.IsNullOrEmpty(reportPath))
            {
                try
                {
                    using (StreamWriter writer = new StreamWriter(reportPath))
                    {
                        writer.WriteLine("Duplicate named ranges detected:");
                        foreach (string dupName in duplicateNames)
                        {
                            List<AsposeRange> ranges = nameGroups[dupName];
                            writer.WriteLine($"Name: \"{dupName}\" appears {ranges.Count} times.");
                            foreach (AsposeRange r in ranges)
                            {
                                writer.WriteLine($"  Address: {r.Address}");
                            }
                        }
                    }
                    Console.WriteLine($"Report written to: {reportPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to write report file: {ex.Message}");
                }
            }

            // Set a non‑zero exit code to indicate the issue
            Environment.ExitCode = 1;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error processing workbook: {ex.Message}");
            Environment.ExitCode = -1;
        }
    }
}
