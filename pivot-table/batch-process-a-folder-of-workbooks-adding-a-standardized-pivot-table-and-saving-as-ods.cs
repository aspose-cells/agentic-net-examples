// Title: Create a standard pivot table in each Excel workbook of a folder and export the results as ODS using Aspose.Cells for .NET
// Common Searches: asp.net batch add pivot table to all Excel files in a directory and save as ODS | c# process multiple workbooks to generate pivot tables with Aspose.Cells and export to ODS | how to automate pivot table creation for each .xlsx file and convert to ODS using Aspose.Cells | using Aspose.Cells for .NET to insert a standard pivot table into every workbook in a folder | script to loop through Excel files, add a pivot table, and save as ODS format in C#
// Tags: batch pivot table insertion Aspose.Cells | excel to ods conversion with pivot Aspose.Cells | automated workbook processing C# Aspose.Cells | standardized pivot layout creation .NET | pivot table generation from used range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace BatchPivotToOds
{
    // The C# console app validates input and output folders, scans the source directory for .xlsx, .xls, and .xlsm files, loads each workbook, determines the used data range, adds a pivot table named "StandardPivot" (first column as rows, second as columns, third as summed data), applies a medium style, refreshes and calculates the pivot, then saves the workbook as an ODS file in the target folder, while skipping unsupported files and handling errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchPivotToOds <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\": {ex.Message}");
                    return;
                }
            }

            // Process each workbook file (support .xlsx, .xls, .xlsm)
            string[] supportedExtensions = new[] { ".xlsx", ".xls", ".xlsm" };
            string[] files = Directory.GetFiles(inputFolder);

            foreach (string filePath in files)
            {
                try
                {
                    string ext = Path.GetExtension(filePath).ToLowerInvariant();
                    if (Array.IndexOf(supportedExtensions, ext) < 0)
                    {
                        Console.WriteLine($"Skipping unsupported file \"{Path.GetFileName(filePath)}\".");
                        continue;
                    }

                    Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                    // Load workbook
                    Workbook workbook = new Workbook(filePath);
                    Worksheet sheet = workbook.Worksheets[0]; // Use the first worksheet

                    // Determine used range
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    if (maxRow < 1 || maxCol < 2)
                    {
                        Console.WriteLine($"  Warning: Not enough data to create a pivot table in \"{Path.GetFileName(filePath)}\". Skipping.");
                        continue;
                    }

                    // Build source data range string (e.g., "A1:C10")
                    string startCell = CellsHelper.CellIndexToName(0, 0);
                    string endCell = CellsHelper.CellIndexToName(maxRow, maxCol);
                    string sourceRange = $"={sheet.Name}!{startCell}:{endCell}";

                    // Destination for pivot table (place it a few rows below the data)
                    int destRow = maxRow + 3;
                    string destCell = CellsHelper.CellIndexToName(destRow, 0); // column A

                    // Add pivot table
                    PivotTableCollection pivots = sheet.PivotTables;
                    int pivotIndex = pivots.Add(sourceRange, destCell, "StandardPivot");
                    PivotTable pivot = pivots[pivotIndex];

                    // Standardized field configuration:
                    // - First column as Row field
                    // - Second column as Column field (if exists)
                    // - Third column as Data field (sum)
                    pivot.AddFieldToArea(PivotFieldType.Row, 0); // column index 0
                    if (maxCol >= 1)
                        pivot.AddFieldToArea(PivotFieldType.Column, 1); // column index 1
                    if (maxCol >= 2)
                        pivot.AddFieldToArea(PivotFieldType.Data, 2); // column index 2

                    // Set a default style
                    pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                    // Refresh and calculate data
                    pivot.RefreshData();
                    pivot.CalculateData();

                    // Save as ODS
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".ods";
                    string outputPath = Path.Combine(outputFolder, outputFileName);
                    workbook.Save(outputPath, SaveFormat.Ods);

                    Console.WriteLine($"  Saved ODS file to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
