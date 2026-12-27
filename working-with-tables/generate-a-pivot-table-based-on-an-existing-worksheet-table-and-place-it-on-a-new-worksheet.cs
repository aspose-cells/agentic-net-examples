using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables; // For ListObject and ListColumn

namespace PivotTableGenerator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook that already contains a worksheet table (ListObject)
                Workbook workbook = new Workbook(inputPath);

                // Assume the first worksheet holds the source table
                Worksheet sourceSheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one table
                if (sourceSheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("Error: No table (ListObject) found in the source worksheet.");
                    return;
                }

                // Get the first table in the worksheet
                ListObject sourceTable = sourceSheet.ListObjects[0];

                // Build the source data range string in A1 style (e.g., =Sheet1!$A$1:$D$20)
                Aspose.Cells.Range dataRange = sourceTable.DataRange;
                int startRow = dataRange.FirstRow;
                int startColumn = dataRange.FirstColumn;
                int endRow = startRow + dataRange.RowCount - 1;
                int endColumn = startColumn + dataRange.ColumnCount - 1;

                string startAddress = CellsHelper.CellIndexToName(startRow, startColumn);
                string endAddress = CellsHelper.CellIndexToName(endRow, endColumn);
                string sourceData = $"={sourceSheet.Name}!${startAddress}:${endAddress}";

                // Create a new worksheet that will host the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotSheet");

                // Add a pivot table to the new worksheet (destination cell A3 -> row index 2, column index 0)
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true // Preserve classic behavior of the obsolete overload
                };

                PivotTable pivotTable = pivotTables.Add(sourceData, 2, 0, options);

                // Add fields to the pivot table using the table's column names
                foreach (ListColumn column in sourceTable.ListColumns)
                {
                    string columnName = column.Name;

                    // Simple heuristic: first column -> Row, second -> Column, rest -> Data
                    if (column == sourceTable.ListColumns[0])
                    {
                        pivotTable.AddFieldToArea(PivotFieldType.Row, columnName);
                    }
                    else if (sourceTable.ListColumns.Count > 1 && column == sourceTable.ListColumns[1])
                    {
                        pivotTable.AddFieldToArea(PivotFieldType.Column, columnName);
                    }
                    else
                    {
                        pivotTable.AddFieldToArea(PivotFieldType.Data, columnName);
                    }
                }

                // Apply a built‑in style to the pivot table
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot table data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // Save the workbook with the new pivot table
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table created successfully and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}