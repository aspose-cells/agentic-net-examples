// Title: Programmatically add slicers to all pivot tables in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add slicer to each pivot table in a workbook | loop through worksheets and create slicers for pivot tables using Aspose.Cells | batch generate slicers for multiple pivot tables in Excel with Aspose.Cells .NET | automate slicer placement for pivot tables in C# Aspose.Cells example | how to connect a slicer to a pivot table programmatically with Aspose.Cells | Aspose.Cells set slicer style and position for Excel pivot tables in C#
// Tags: Aspose.Cells programmatic slicer creation | C# batch slicer addition for Excel pivot tables | automated slicer positioning with Aspose.Cells | pivot table slicer connection Aspose.Cells | Excel workbook slicer generation .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace BatchSlicerCreator
{
    // The sample loads an Excel file, iterates over every worksheet and its pivot tables, selects an appropriate field (row, column, or data), and adds a slicer for each pivot table at a calculated position. Each slicer is linked to its pivot table, and the workbook is saved with the new slicers.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_with_slicers.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    PivotTableCollection pivotTables = worksheet.PivotTables;
                    if (pivotTables == null || pivotTables.Count == 0)
                        continue; // No pivot tables on this sheet

                    Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains {pivotTables.Count} pivot table(s).");

                    // Determine a column to place slicers (right side of existing data)
                    int startColumn = worksheet.Cells.MaxColumn + 2;

                    // Loop over each pivot table on the current worksheet
                    for (int p = 0; p < pivotTables.Count; p++)
                    {
                        try
                        {
                            PivotTable pivot = pivotTables[p];
                            Console.WriteLine($"Processing PivotTable \"{pivot.Name}\".");

                            // Choose a field for the slicer:
                            // Prefer the first Row field, then Column field, then Data field.
                            PivotField field = null;
                            if (pivot.RowFields != null && pivot.RowFields.Count > 0)
                                field = pivot.RowFields[0];
                            else if (pivot.ColumnFields != null && pivot.ColumnFields.Count > 0)
                                field = pivot.ColumnFields[0];
                            else if (pivot.DataFields != null && pivot.DataFields.Count > 0)
                                field = pivot.DataFields[0];

                            if (field == null)
                            {
                                Console.WriteLine($"  No suitable field found for slicer on PivotTable \"{pivot.Name}\" – skipping.");
                                continue;
                            }

                            // Position the slicer: each slicer gets its own row block (5 rows height)
                            int startRow = p * 5;

                            // Add the slicer (field overload not available; use name overload)
                            int slicerIndex = worksheet.Slicers.Add(pivot, startRow, startColumn, $"Slicer_{pivot.Name}_{field.Name}");
                            Slicer slicer = worksheet.Slicers[slicerIndex];

                            // Ensure the slicer is connected to the pivot table (Add already does this, but call for safety)
                            slicer.AddPivotConnection(pivot);

                            // Optional: set a visual style for the slicer if supported
                            // slicer.SlicerStyle = SlicerStyleType.SlicerStyleLight1; // Removed due to API incompatibility

                            Console.WriteLine($"  Slicer \"{slicer.Name}\" added at row {startRow}, column {startColumn}.");
                        }
                        catch (Exception exPivot)
                        {
                            Console.WriteLine($"  Error processing PivotTable index {p}: {exPivot.Message}");
                        }
                    }
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    Directory.CreateDirectory(outputDir);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with slicers to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
