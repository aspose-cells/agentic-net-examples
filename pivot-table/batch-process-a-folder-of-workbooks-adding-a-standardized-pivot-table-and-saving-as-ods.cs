// Title: Batch add a standardized pivot table to each workbook in a folder and save the results as ODS using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells batch add pivot table to all Excel files in a directory | how to create a standard pivot table for each workbook and export to ODS with Aspose.Cells | automate pivot table generation and ODS conversion for multiple spreadsheets in .NET | Aspose.Cells example for processing a folder of .xlsx files and inserting a pivot table | save Excel workbooks with new pivot tables as OpenDocument Spreadsheet using C#
// Tags: Aspose.Cells batch pivot table generation | add pivot table to Excel workbook C# | save workbook as ODS Aspose.Cells | standard pivot table style medium9 | process multiple Excel files .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace BatchPivotToOds
{
    // Iterates through supported Excel files in a specified input folder, adds a predefined pivot table (first column as rows, second as columns, last column as summed data) to the first worksheet, applies the Medium9 style, refreshes and calculates the pivot, then saves each workbook as an ODS file in an output folder using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output directories.
            // You can change these paths as needed or pass them via command‑line arguments.
            string inputFolder = args.Length > 0 ? args[0] : "InputWorkbooks";
            string outputFolder = args.Length > 1 ? args[1] : "OutputWorkbooks";

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            Directory.CreateDirectory(outputFolder);

            // Supported workbook extensions.
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".csv" };
            string[] files = Directory.GetFiles(inputFolder);

            int processedCount = 0;
            foreach (string filePath in files)
            {
                try
                {
                    string ext = Path.GetExtension(filePath).ToLowerInvariant();
                    if (Array.IndexOf(extensions, ext) < 0)
                    {
                        Console.WriteLine($"Skipping unsupported file: {Path.GetFileName(filePath)}");
                        continue;
                    }

                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Use the first worksheet for pivot creation.
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Determine the used range.
                    int maxRow = cells.MaxDataRow;      // zero‑based
                    int maxCol = cells.MaxDataColumn;   // zero‑based

                    if (maxRow < 0 || maxCol < 0)
                    {
                        Console.WriteLine($"  No data found in worksheet \"{sheet.Name}\". Skipping.");
                        continue;
                    }

                    // Build the source data range string, e.g. "=Sheet1!A1:C10"
                    string startCell = cells[0, 0].Name; // "A1"
                    string endCell = cells[maxRow, maxCol].Name;
                    string sourceRange = $"={sheet.Name}!{startCell}:{endCell}";

                    // Destination for the pivot table (top‑left corner). Choose a cell far enough to avoid overlap.
                    string destinationCell = "J2";

                    // Create the pivot table.
                    PivotTableCollection pivots = sheet.PivotTables;
                    int pivotIndex = pivots.Add(sourceRange, destinationCell, "StandardPivot");
                    PivotTable pivot = pivots[pivotIndex];

                    // Add fields to the pivot table.
                    // Strategy:
                    //   - First column -> Row field
                    //   - Second column (if exists) -> Column field
                    //   - Last column -> Data field (sum)
                    // Adjust when the worksheet has fewer columns.
                    if (maxCol >= 0)
                    {
                        pivot.AddFieldToArea(PivotFieldType.Row, 0);
                    }

                    if (maxCol >= 1)
                    {
                        pivot.AddFieldToArea(PivotFieldType.Column, 1);
                    }

                    // Data field: use the last column index.
                    pivot.AddFieldToArea(PivotFieldType.Data, maxCol);
                    // Optionally set the aggregation function (default is Sum).
                    // pivot.DataFields[0].Function = PivotFieldFunction.Sum;

                    // Apply a built‑in style for consistency.
                    pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                    // Refresh and calculate the pivot data.
                    pivot.RefreshData();
                    pivot.CalculateData();

                    // Prepare output file name with .ods extension.
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".ods";
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    // Save as ODS.
                    workbook.Save(outputPath, SaveFormat.Ods);

                    Console.WriteLine($"  Saved ODS file: {outputFileName}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine($"Batch processing completed. {processedCount} file(s) converted.");
        }
    }
}
