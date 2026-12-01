// Title: Batch generate pivot tables for all .xlsx workbooks in a folder using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells create pivot table for each Excel file in a directory | How to automate pivot table creation across multiple .xlsx files with Aspose.Cells | Batch processing Excel workbooks to add pivot tables using Aspose.Cells .NET | Command‑line tool for generating pivot tables in all workbooks in a folder | Aspose.Cells script to add a pivot table to the first worksheet of every .xlsx file
// Tags: Aspose.Cells batch pivot table generation | C# add pivot table to first worksheet | process multiple .xlsx files programmatically | save workbook with _pivot suffix Aspose.Cells | automate pivot table creation Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace BatchPivotGenerator
{
    // A C# console application that accepts a folder path, enumerates every .xlsx file, loads the first worksheet, determines the used data range, and programmatically adds a pivot table using the first three columns as row, column, and data fields. The pivot table is styled, refreshed, and the workbook is saved alongside the original with a "_pivot.xlsx" suffix, while providing progress logging and error handling for batch processing.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: BatchPivotGenerator <input-directory>");
                return;
            }

            string inputDirectory = args[0];

            if (!Directory.Exists(inputDirectory))
            {
                Console.WriteLine($"Error: The directory \"{inputDirectory}\" does not exist.");
                return;
            }

            // Prepare output directory (same as input, but we will write files next to originals)
            string[] excelFiles = Directory.GetFiles(inputDirectory, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (excelFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in \"{inputDirectory}\".");
                return;
            }

            Console.WriteLine($"Found {excelFiles.Length} workbook(s). Processing...");

            foreach (string filePath in excelFiles)
            {
                try
                {
                    Console.WriteLine($"\nProcessing \"{Path.GetFileName(filePath)}\"...");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);
                    Worksheet sheet = workbook.Worksheets[0]; // Use the first worksheet
                    Cells cells = sheet.Cells;

                    // Determine the used range
                    int maxRow = cells.MaxDataRow;      // zero‑based index of last row with data
                    int maxCol = cells.MaxDataColumn;   // zero‑based index of last column with data

                    if (maxRow < 1 || maxCol < 2)
                    {
                        Console.WriteLine("  Skipped: Not enough data to create a pivot table (need at least 3 columns and 2 rows).");
                        continue;
                    }

                    // Build the source data range string, e.g. "=Sheet1!A1:C10"
                    string sourceRange = $"=Sheet1!A1:{CellsHelper.CellIndexToName(maxRow, maxCol)}";

                    // Destination cell for the pivot table (place it a few rows below the data)
                    string destinationCell = $"A{maxRow + 3}";

                    // Add a new pivot table
                    PivotTableCollection pivots = sheet.PivotTables;
                    int pivotIndex = pivots.Add(sourceRange, destinationCell, "PivotTable1");
                    PivotTable pivot = pivots[pivotIndex];

                    // Retrieve column headers from the first row
                    string[] headers = new string[maxCol + 1];
                    for (int col = 0; col <= maxCol; col++)
                    {
                        headers[col] = cells[0, col].StringValue?.Trim();
                        if (string.IsNullOrEmpty(headers[col]))
                        {
                            // Fallback to generic column name if header is empty
                            headers[col] = $"Column{col + 1}";
                        }
                    }

                    // Add fields to the pivot table:
                    //   - First column as Row field
                    //   - Second column as Column field
                    //   - Third column as Data field (sum)
                    pivot.AddFieldToArea(PivotFieldType.Row, headers[0]);
                    pivot.AddFieldToArea(PivotFieldType.Column, headers[1]);
                    pivot.AddFieldToArea(PivotFieldType.Data, headers[2]);

                    // Optional: set a style for better readability
                    pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                    // Refresh and calculate the pivot data
                    pivot.RefreshData();
                    pivot.CalculateData();

                    // Save the modified workbook with a new name
                    string outputPath = Path.Combine(
                        Path.GetDirectoryName(filePath)!,
                        Path.GetFileNameWithoutExtension(filePath) + "_pivot.xlsx");

                    workbook.Save(outputPath);
                    Console.WriteLine($"  Success: Pivot table created and saved to \"{Path.GetFileName(outputPath)}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("\nBatch processing completed.");
        }
    }
}
