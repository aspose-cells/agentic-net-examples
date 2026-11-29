// Title: How to remove duplicate values from a named range in an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove duplicate cells within a named range | C# code to clear duplicate entries in an Excel named range using Aspose.Cells | Eliminate repeated values in a specific named range with Aspose.Cells .NET | How to keep only the first occurrence of each value in an Excel named range using Aspose.Cells | Aspose.Cells workbook remove duplicate values from range programmatically
// Tags: Aspose.Cells remove duplicate values named range | C# Aspose.Cells clear duplicate cells | Excel named range duplicate elimination using Aspose.Cells | Aspose.Cells hashset based duplicate detection | Aspose.Cells iterate range cells .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ReplaceDuplicatesInNamedRange
{
    // The example loads an Excel workbook, accesses a specified named range, iterates through each cell, tracks encountered values with a case‑insensitive HashSet, clears any subsequent duplicate cells, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";
            const string namedRangeName = "MyRange"; // Change to your actual named range

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the named range from the global names collection
                Name namedRange = workbook.Worksheets.Names[namedRangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Named range \"{namedRangeName}\" not found.");
                    return;
                }

                // Get the address that the named range refers to (e.g., "A1:C10")
                string rangeAddress = namedRange.RefersTo ?? string.Empty;
                if (rangeAddress.StartsWith("="))
                    rangeAddress = rangeAddress.Substring(1);

                // Create a Range object for easier iteration
                Aspose.Cells.Range range = worksheet.Cells.CreateRange(rangeAddress);

                // Keep track of values we have already processed (case‑insensitive)
                HashSet<string> processedValues = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // Iterate through each cell in the range
                for (int row = 0; row < range.RowCount; row++)
                {
                    for (int col = 0; col < range.ColumnCount; col++)
                    {
                        Cell cell = worksheet.Cells[range.FirstRow + row, range.FirstColumn + col];
                        string cellValue = cell.StringValue?.Trim();

                        // Skip empty cells
                        if (string.IsNullOrEmpty(cellValue))
                            continue;

                        // If the value has already been seen, clear the duplicate cell
                        if (processedValues.Contains(cellValue))
                        {
                            cell.PutValue(string.Empty);
                        }
                        else
                        {
                            // First occurrence – remember it
                            processedValues.Add(cellValue);
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Duplicate entries removed. Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
