// Title: Validate rendered pivot tables in an ODS workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# code to check if a pivot table in an ODS file has a non‑empty DataBodyRange using Aspose.Cells | How to programmatically refresh pivot cache and verify pivot fields in an ODS workbook with Aspose.Cells | Detect missing row or data fields in ODS pivot tables via Aspose.Cells C# example | Iterate worksheets and list pivot tables in an ODS file using Aspose.Cells for .NET
// Tags: Aspose.Cells ODS pivot table validation | Aspose.Cells pivot cache update | ODS pivot data area verification | enumerate pivot tables Aspose.Cells worksheet | count non‑blank cells in pivot data area C# | verify row and data fields in ODS pivot

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample loads an ODS workbook with Aspose.Cells, walks through each worksheet, and locates any pivot tables. For each pivot it refreshes the cache, recalculates data, checks that the DataBodyRange is not empty, counts non‑blank cells in the data area, and confirms the presence of at least one row field and one data field, outputting detailed validation results.
class Program
{
    static void Main(string[] args)
    {
        // Determine ODS file path (allow command‑line override)
        string odsPath = "sample.ods";
        if (args.Length > 0)
            odsPath = args[0];

        // Verify that the file exists before attempting to load it
        if (!File.Exists(odsPath))
        {
            Console.WriteLine($"File not found: {odsPath}");
            return;
        }

        try
        {
            // Load the workbook; Aspose.Cells auto‑detects ODS format
            Workbook workbook = new Workbook(odsPath);
            bool pivotFound = false;

            // Iterate through all worksheets in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                PivotTableCollection pivots = sheet.PivotTables;
                if (pivots == null || pivots.Count == 0)
                    continue;

                foreach (PivotTable pivot in pivots)
                {
                    try
                    {
                        pivotFound = true;
                        Console.WriteLine($"Found PivotTable \"{pivot.Name}\" in worksheet \"{sheet.Name}\".");

                        // Refresh the pivot cache (new API) and recalculate data
                        pivot.PivotCache?.Refresh();
                        pivot.CalculateData();

                        // Retrieve the data body range of the pivot table
                        CellArea dataRange = pivot.DataBodyRange;
                        bool dataRangeIsEmpty = dataRange.StartRow == 0 && dataRange.StartColumn == 0 &&
                                                dataRange.EndRow == 0 && dataRange.EndColumn == 0;

                        if (dataRangeIsEmpty)
                        {
                            Console.WriteLine("  DataBodyRange is empty – pivot may not be rendered correctly.");
                        }
                        else
                        {
                            Console.WriteLine($"  DataBodyRange: Rows {dataRange.StartRow}-{dataRange.EndRow}, Columns {dataRange.StartColumn}-{dataRange.EndColumn}");

                            // Count non‑blank cells within the data range
                            int nonBlankCount = 0;
                            for (int r = dataRange.StartRow; r <= dataRange.EndRow; r++)
                            {
                                for (int c = dataRange.StartColumn; c <= dataRange.EndColumn; c++)
                                {
                                    Cell cell = sheet.Cells[r, c];
                                    // Consider a cell non‑blank if its type is not Null
                                    if (cell != null && cell.Type != CellValueType.IsNull)
                                        nonBlankCount++;
                                }
                            }
                            Console.WriteLine($"  Non‑blank cells in data area: {nonBlankCount}");
                        }

                        // Sanity checks: ensure at least one row field and one data field exist
                        bool hasRowFields = pivot.RowFields != null && pivot.RowFields.Count > 0;
                        bool hasDataFields = pivot.DataFields != null && pivot.DataFields.Count > 0;

                        Console.WriteLine($"  Row fields count: {(hasRowFields ? pivot.RowFields.Count.ToString() : "0")}");
                        Console.WriteLine($"  Data fields count: {(hasDataFields ? pivot.DataFields.Count.ToString() : "0")}");
                    }
                    catch (Exception exPivot)
                    {
                        Console.WriteLine($"  Error processing pivot \"{pivot?.Name}\": {exPivot.Message}");
                    }
                }
            }

            if (!pivotFound)
                Console.WriteLine("No pivot tables were found in the ODS file.");
            else
                Console.WriteLine("Pivot table validation completed.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while processing the ODS file: {ex.Message}");
        }
    }
}
