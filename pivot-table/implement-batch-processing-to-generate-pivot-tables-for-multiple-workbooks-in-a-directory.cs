// Title: Batch generate pivot tables for all .xlsx workbooks in a folder using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells create pivot table for each Excel file in a directory | How to automate pivot table creation across multiple .xlsx workbooks with Aspose.Cells | Batch processing of Excel files to add pivot tables using Aspose.Cells .NET | Aspose.Cells C# generate pivot tables in bulk for a folder of workbooks | Program to insert a pivot table into every workbook in a folder using Aspose.Cells
// Tags: batch pivot table creation Aspose.Cells | add pivot tables to multiple Excel workbooks C# | Aspose.Cells generate pivot tables in folder | automate Excel pivot table insertion .NET | apply pivot table style Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace BatchPivotGenerator
{
    // The C# console app scans a specified input folder for .xlsx files, loads each workbook with Aspose.Cells, determines the used data range, and adds a pivot table on the first worksheet using the first three columns as row, column, and data fields. It applies a built‑in style, refreshes and calculates the pivot data, then saves the modified workbook to an output folder with a '_withPivot.xlsx' suffix.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            string inputDir = args.Length > 0 ? args[0] : "InputWorkbooks";
            string outputDir = args.Length > 1 ? args[1] : "OutputWorkbooks";

            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
                Console.WriteLine($"Created output directory: {outputDir}");
            }

            string[] workbookFiles = Directory.GetFiles(inputDir, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputDir}");
                return;
            }

            foreach (string filePath in workbookFiles)
            {
                try
                {
                    Console.WriteLine($"Processing workbook: {filePath}");
                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Use the first worksheet for pivot creation.
                    Worksheet worksheet = workbook.Worksheets[0];
                    string sheetName = worksheet.Name;

                    // Determine the used range.
                    int maxDataRow = worksheet.Cells.MaxDataRow;
                    int maxDataColumn = worksheet.Cells.MaxDataColumn;

                    if (maxDataRow < 1 || maxDataColumn < 2)
                    {
                        Console.WriteLine($"Insufficient data in {filePath}. Skipping.");
                        continue;
                    }

                    // Build the source data range string, e.g., =Sheet1!A1:C10
                    string sourceRange = $"={sheetName}!A1:{GetCellReference(maxDataRow, maxDataColumn)}";

                    // Destination cell for the pivot table.
                    string destinationCell = "E5";

                    // Unique pivot table name.
                    string pivotTableName = Path.GetFileNameWithoutExtension(filePath) + "_Pivot";

                    // Add the pivot table.
                    int pivotIndex = worksheet.PivotTables.Add(sourceRange, destinationCell, pivotTableName);
                    PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

                    // Retrieve field names from the first row.
                    string rowFieldName = worksheet.Cells[0, 0].StringValue;
                    string columnFieldName = worksheet.Cells[0, 1].StringValue;
                    string dataFieldName = worksheet.Cells[0, 2].StringValue;

                    // Add fields to the pivot table.
                    pivotTable.AddFieldToArea(PivotFieldType.Row, rowFieldName);
                    pivotTable.AddFieldToArea(PivotFieldType.Column, columnFieldName);
                    pivotTable.AddFieldToArea(PivotFieldType.Data, dataFieldName);

                    // Apply a built‑in style.
                    pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                    // Refresh and calculate the pivot data.
                    pivotTable.RefreshData();
                    pivotTable.CalculateData();

                    // Save the modified workbook.
                    string outputFilePath = Path.Combine(
                        outputDir,
                        Path.GetFileNameWithoutExtension(filePath) + "_withPivot.xlsx");

                    workbook.Save(outputFilePath);
                    Console.WriteLine($"Successfully saved: {outputFilePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <param name="rowIndex">Zero‑based row index.</param>
        /// <param name="columnIndex">Zero‑based column index.</param>
        /// <returns>Cell reference string, e.g., "C10".</returns>
        private static string GetCellReference(int rowIndex, int columnIndex)
        {
            // Convert column index to letters.
            int dividend = columnIndex + 1;
            string columnName = string.Empty;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Convert row index to 1‑based number.
            int rowNumber = rowIndex + 1;
            return $"{columnName}{rowNumber}";
        }
    }
}
