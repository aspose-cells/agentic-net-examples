// Title: How to enumerate workbook‑scoped named ranges and output their names using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells retrieve all workbook scoped named ranges | how to get named range names from an Excel file using Aspose.Cells | example code to list Excel named ranges with Aspose.Cells .NET | display named range addresses in console using Aspose.Cells C# | Aspose.Cells GetNamedRanges usage for .xlsx files
// Tags: Aspose.Cells GetNamedRanges method | enumerate workbook named ranges C# | list Excel named ranges with Aspose.Cells | output named range names to console .NET | retrieve named range addresses Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace ListWorkbookNamedRanges
{
    // The sample program accepts a path to an Excel workbook, loads it with Aspose.Cells, calls Workbook.Worksheets.GetNamedRanges() to obtain all workbook‑scoped named ranges, and writes each range's Name and RefersTo address to the console while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ListWorkbookNamedRanges <path-to-workbook>");
                Console.WriteLine("Example: ListWorkbookNamedRanges sample.xlsx");
                return;
            }

            string workbookPath = args[0];

            // Ensure the workbook file exists before attempting to load it.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // Retrieve all workbook‑scoped named ranges.
                    AsposeRange[] namedRanges = workbook.Worksheets.GetNamedRanges();

                    if (namedRanges == null || namedRanges.Length == 0)
                    {
                        Console.WriteLine("No workbook‑scoped named ranges were found.");
                    }
                    else
                    {
                        Console.WriteLine($"Found {namedRanges.Length} workbook‑scoped named range(s):");
                        foreach (AsposeRange range in namedRanges)
                        {
                            // Skip ranges without a defined name.
                            if (!string.IsNullOrEmpty(range.Name))
                            {
                                Console.WriteLine($"- {range.Name} (Address: {range.RefersTo})");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // Handle unexpected errors (e.g., corrupted file, licensing issues).
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
