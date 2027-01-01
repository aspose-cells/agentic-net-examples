// Title: Extract distinct column headers from the first row of an Excel worksheet with Aspose.Cells for .NET (C#)
// Common Searches: C# code to list unique headers from the first row of an Excel sheet using Aspose.Cells | how to get distinct column names in the top row with Aspose.Cells .NET | retrieve non‑duplicate header values from row 1 of an Excel file in C# | using Aspose.Cells to enumerate first‑row cells and collect unique headers | read Excel first row and output case‑insensitive unique column titles with Aspose.Cells
// Tags: extract unique column headers Aspose.Cells | enumerate first row cells C# | MaxDataColumn determine last populated column | case‑insensitive header HashSet .NET | read Excel worksheet headers Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace UniqueColumnHeaders
{
    // The sample program accepts a path to an Excel file, loads it with Aspose.Cells, verifies that at least one worksheet exists, and uses Cells.MaxDataColumn to locate the last occupied column in row 0. It iterates over each cell in that row, trims the string value, skips empty entries, and adds the header to a case‑insensitive HashSet to guarantee uniqueness. Finally, it prints the distinct column headers found or indicates none were present, with comprehensive error handling for missing files and empty workbooks.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length != 1)
            {
                Console.WriteLine("Usage: UniqueColumnHeaders <excel-file-path>");
                return;
            }

            string inputPath = args[0];

            // Verify that the file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(inputPath);

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Determine the last column that contains data in the first row
                // MaxDataColumn returns the zero‑based index of the last column with data.
                int lastColumnIndex = cells.MaxDataColumn;

                // If the sheet is completely empty, MaxDataColumn will be -1
                if (lastColumnIndex < 0)
                {
                    Console.WriteLine("The first row contains no data.");
                    return;
                }

                // Use a HashSet to store distinct header values (case‑insensitive)
                HashSet<string> uniqueHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // Enumerate cells in the first row (row index 0)
                for (int col = 0; col <= lastColumnIndex; col++)
                {
                    Cell cell = cells[0, col];
                    // Treat null or empty cells as non‑header values
                    if (cell == null || cell.Value == null)
                        continue;

                    string header = cell.StringValue?.Trim();

                    // Skip empty strings after trimming
                    if (string.IsNullOrEmpty(header))
                        continue;

                    // Add to the set; HashSet ensures uniqueness
                    if (uniqueHeaders.Add(header))
                    {
                        // Header was newly added – you could handle it here if needed
                    }
                }

                // Output the results
                Console.WriteLine("Unique column headers found in the first row:");
                if (uniqueHeaders.Count == 0)
                {
                    Console.WriteLine("(none)");
                }
                else
                {
                    int index = 1;
                    foreach (string header in uniqueHeaders)
                    {
                        Console.WriteLine($"{index}. {header}");
                        index++;
                    }
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display a meaningful message
                Console.WriteLine($"An error occurred while processing the file: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
