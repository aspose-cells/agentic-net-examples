// Title: Add slicers for every column of an Excel table and stack them vertically with equal spacing using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells create slicer for each table column and position them vertically | How to programmatically add multiple slicers to an Excel worksheet with Aspose.Cells | Set uniform row spacing between slicers in Aspose.Cells C# example | Aspose.Cells automatically generate a table if none exists before adding slicers | Adjust slicer height in points using Aspose.Cells API
// Tags: Aspose.Cells add slicers to ListObject columns | vertical slicer alignment with row spacing Aspose.Cells | set slicer height points Aspose.Cells | auto-create Excel table when missing Aspose.Cells | C# programmatic slicer placement on worksheet

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Tables;

namespace SlicerDemo
{
    // The sample checks for an input workbook, creates a simple table if the file is absent, loads the workbook, ensures a ListObject exists, then adds a slicer for each table column starting at the top-left cell with a configurable row gap, sets a default slicer height of 100 points when needed, and saves the modified file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output_with_slicers.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a simple workbook with a table.
                if (!File.Exists(inputPath))
                {
                    var wb = new Workbook();
                    var ws = wb.Worksheets[0];
                    ws.Cells["A1"].PutValue("Category");
                    ws.Cells["B1"].PutValue("Value");
                    ws.Cells["A2"].PutValue("A");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["A3"].PutValue("B");
                    ws.Cells["B3"].PutValue(20);
                    // Add a table covering the data range.
                    ws.ListObjects.Add(0, 0, 2, 1, true);
                    wb.Save(inputPath, SaveFormat.Xlsx);
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Ensure there is at least one table (ListObject) on the sheet.
                // If none exists, create a table from the used range.
                // ------------------------------------------------------------
                ListObject table;
                if (sheet.ListObjects.Count > 0)
                {
                    table = sheet.ListObjects[0];
                }
                else
                {
                    // Determine the used range.
                    var usedRange = sheet.Cells.MaxDisplayRange;
                    int startRow = usedRange.FirstRow;
                    int startColumn = usedRange.FirstColumn;
                    int endRow = startRow + usedRange.RowCount - 1;
                    int endColumn = startColumn + usedRange.ColumnCount - 1;

                    int tableIndex = sheet.ListObjects.Add(startRow, startColumn, endRow, endColumn, true);
                    table = sheet.ListObjects[tableIndex];
                }

                // ------------------------------------------------------------
                // Create slicers for each column of the table and align them vertically.
                // ------------------------------------------------------------
                const int slicerStartRow = 0;      // first row where slicers will be placed
                const int slicerStartColumn = 0;   // column where slicers will be placed
                const int rowSpacing = 5;          // rows between slicers

                for (int i = 0; i < table.ListColumns.Count; i++)
                {
                    // Add slicer for the i‑th column.
                    int slicerIndex = sheet.Slicers.Add(table, table.ListColumns[i], slicerStartRow + i * rowSpacing, slicerStartColumn);
                    Slicer slicer = sheet.Slicers[slicerIndex];

                    // Adjust height if not set (using points).
                    if (slicer.Shape.HeightPt <= 0)
                    {
                        slicer.Shape.HeightPt = 100; // default height in points
                    }
                }

                // ------------------------------------------------------------
                // Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
