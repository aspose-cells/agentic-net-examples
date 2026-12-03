// Title: Create a case‑insensitive header‑to‑column index dictionary from the first row of an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to build a header lookup dictionary from an Excel sheet with Aspose.Cells C# | Aspose.Cells iterate first row to get column numbers by header name | C# read Excel column index for a given header using Aspose.Cells | skip empty and duplicate headers when mapping Excel columns in .NET | convert zero‑based column index to Excel column letter Aspose.Cells C#
// Tags: header row iteration Aspose.Cells | column index mapping dictionary C# | case‑insensitive header mapping Aspose.Cells | duplicate header handling Aspose.Cells | zero‑based column index to Excel column name Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace HeaderIndexMapper
{
    // The example loads or creates an Excel workbook, iterates the first row to collect non‑empty header strings, and builds a case‑insensitive dictionary that maps each header to its zero‑based column index while warning about duplicate headers. It then prints the mapping, demonstrates retrieving a column index by header name, and shows how to convert the index to an Excel column letter.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file. Change as needed.
            string excelPath = "input.xlsx";

            // Ensure Aspose.Cells license is applied if you have one.
            // Uncomment and set the correct path to your license file.
            // var license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook;

            // Load existing workbook or create a sample one.
            if (File.Exists(excelPath))
            {
                try
                {
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded workbook from \"{excelPath}\".");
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
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Populate header row (row index 0)
                sheet.Cells[0, 0].PutValue("ID");
                sheet.Cells[0, 1].PutValue("Name");
                sheet.Cells[0, 2].PutValue("Age");
                sheet.Cells[0, 3].PutValue("Country");

                // Add a couple of data rows for completeness
                sheet.Cells[1, 0].PutValue(1);
                sheet.Cells[1, 1].PutValue("Alice");
                sheet.Cells[1, 2].PutValue(30);
                sheet.Cells[1, 3].PutValue("USA");

                sheet.Cells[2, 0].PutValue(2);
                sheet.Cells[2, 1].PutValue("Bob");
                sheet.Cells[2, 2].PutValue(25);
                sheet.Cells[2, 3].PutValue("Canada");

                // Save the sample workbook so the user can see it.
                try
                {
                    workbook.Save(excelPath);
                    Console.WriteLine($"Sample workbook created and saved to \"{excelPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // Get the first worksheet (you can change the index or name as required)
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the used column count in the header row.
            int maxColumn = cells.MaxColumn; // zero‑based index of the last column with data

            // Build a lookup dictionary: header text -> column index (zero‑based)
            var headerLookup = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            // Iterate over each column in the first row (row index 0)
            for (int col = 0; col <= maxColumn; col++)
            {
                // Retrieve the cell value as string; Trim to avoid leading/trailing spaces.
                string? header = cells[0, col].StringValue?.Trim();

                // Skip empty cells
                if (string.IsNullOrEmpty(header))
                {
                    continue;
                }

                // If duplicate header names exist, keep the first occurrence and warn about duplicates.
                if (headerLookup.ContainsKey(header))
                {
                    Console.WriteLine($"Warning: Duplicate header \"{header}\" found at column {col}. Ignoring this occurrence.");
                    continue;
                }

                headerLookup[header] = col;
            }

            // Output the mapping
            Console.WriteLine("\nHeader to Column Index Mapping (zero‑based):");
            foreach (var kvp in headerLookup)
            {
                // Convert column index to Excel column name for readability (optional)
                string excelColumnName = CellIndexToName(0, kvp.Value).Replace("1", ""); // remove row part
                Console.WriteLine($"Header \"{kvp.Key}\" => Index {kvp.Value} (Excel Column {excelColumnName})");
            }

            // Example usage: retrieve a column index by header name
            string targetHeader = "Age";
            if (headerLookup.TryGetValue(targetHeader, out int ageColumnIndex))
            {
                Console.WriteLine($"\nColumn index for \"{targetHeader}\" is {ageColumnIndex}.");
                // Demonstrate reading a value from the second data row (row index 2)
                int dataRow = 2; // third row in the sheet (0‑based)
                var ageCell = cells[dataRow, ageColumnIndex];
                Console.WriteLine($"Value at row {dataRow + 1}, column \"{targetHeader}\": {ageCell.Value}");
            }
            else
            {
                Console.WriteLine($"\nHeader \"{targetHeader}\" not found in the worksheet.");
            }
        }

        // Convert zero‑based row/column indices to an Excel cell name (e.g., A1, B2).
        private static string CellIndexToName(int row, int column)
        {
            // Aspose.Cells provides CellsHelper for this conversion.
            return CellsHelper.CellIndexToName(row, column);
        }
    }
}
