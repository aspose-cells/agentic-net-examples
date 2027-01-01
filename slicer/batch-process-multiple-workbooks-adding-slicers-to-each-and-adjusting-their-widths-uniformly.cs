// Title: Batch add a slicer with uniform width to each Excel workbook in a folder using Aspose.Cells for .NET
// Common Searches: C# program to add a slicer to all .xlsx files in a directory with Aspose.Cells | How to set the same slicer width for multiple Excel workbooks using Aspose.Cells .NET | Automate pivot table creation and slicer insertion for a batch of Excel files in C# | Command‑line tool to apply a fixed slicer style to every workbook in a folder with Aspose.Cells | Example of processing many Excel workbooks and adding slicers via Aspose.Cells for .NET
// Tags: batch slicer insertion Aspose.Cells .NET | uniform slicer width C# | pivot table creation Aspose.Cells | process multiple Excel workbooks programmatically | apply slicer style Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace BatchSlicerProcessor
{
    // The sample loads each .xlsx file from a specified input folder, ensures a pivot table exists (creating one from the data range if necessary), adds a slicer for the first row field, sets the slicer's width to a constant 200 pixels, applies a light style, and saves the modified workbook to an output folder, enabling uniform slicer appearance across a batch of Excel workbooks.
    class Program
    {
        // Uniform width to apply to all slicers (in pixels)
        private const double UniformSlicerWidth = 200.0;

        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchSlicerProcessor <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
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
                    Console.WriteLine($"Failed to create output folder: {outputFolder}. Error: {ex.Message}");
                    return;
                }
            }

            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputFolder}");
                return;
            }

            foreach (string filePath in workbookFiles)
            {
                try
                {
                    Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");
                    ProcessWorkbook(filePath, outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing {Path.GetFileName(filePath)}: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        private static void ProcessWorkbook(string sourcePath, string outputFolder)
        {
            // Load the workbook
            Workbook workbook = new Workbook(sourcePath);
            Worksheet sheet = workbook.Worksheets[0]; // Work with the first worksheet

            // Ensure there is data to create a pivot table.
            // If the sheet is empty, create a simple sample table.
            if (sheet.Cells.MaxDataRow < 0 || sheet.Cells.MaxDataColumn < 0)
            {
                PopulateSampleData(sheet);
            }

            // Determine the data range (assumes contiguous data starting at A1)
            int firstRow = sheet.Cells.MinDataRow;
            int firstCol = sheet.Cells.MinDataColumn;
            int lastRow = sheet.Cells.MaxDataRow;
            int lastCol = sheet.Cells.MaxDataColumn;

            // Create a pivot table if none exists
            PivotTable pivotTable = EnsurePivotTable(sheet, firstRow, firstCol, lastRow, lastCol);

            // Add a slicer for the first row field (if any)
            if (pivotTable.RowFields.Count > 0)
            {
                string fieldName = pivotTable.RowFields[0].Name;
                int slicerIndex = sheet.Slicers.Add(pivotTable, fieldName, $"Slicer_{fieldName}");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Apply uniform width
                slicer.Width = UniformSlicerWidth;

                // Optional: set a consistent style
                slicer.StyleType = SlicerStyleType.SlicerStyleLight1;
            }
            else
            {
                Console.WriteLine("Pivot table has no row fields; slicer not added.");
            }

            // Save the modified workbook
            string outputPath = Path.Combine(outputFolder, Path.GetFileName(sourcePath));
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Saved modified workbook to: {outputPath}");
        }

        private static void PopulateSampleData(Worksheet sheet)
        {
            // Simple two‑column sample data
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Fruit");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Vegetable");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("Fruit");
            sheet.Cells["B4"].PutValue(15);
            sheet.Cells["A5"].PutValue("Vegetable");
            sheet.Cells["B5"].PutValue(25);
        }

        private static PivotTable EnsurePivotTable(Worksheet sheet, int firstRow, int firstCol, int lastRow, int lastCol)
        {
            // Check if a pivot table already exists; if so, return the first one.
            if (sheet.PivotTables.Count > 0)
            {
                return sheet.PivotTables[0];
            }

            // Define the source data range string (e.g., "A1:B5")
            string sourceRange = $"{CellIndexToName(firstRow, firstCol)}:{CellIndexToName(lastRow, lastCol)}";

            // Destination for the pivot table (place it a few rows below the data)
            int destRow = lastRow + 2;
            int destCol = firstCol;

            // Add the pivot table
            int pivotIndex = sheet.PivotTables.Add(sourceRange, destRow, destCol, "PivotTable1");
            PivotTable pivotTable = sheet.PivotTables[pivotIndex];

            // Add the first column as a row field and the second column as a data field
            pivotTable.AddFieldToArea(PivotFieldType.Row, 0); // first column (Category)
            pivotTable.AddFieldToArea(PivotFieldType.Data, 1); // second column (Value)

            // Refresh and calculate
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            return pivotTable;
        }

        private static string CellIndexToName(int row, int column)
        {
            // Convert zero‑based row/column indices to Excel A1 style.
            // Column conversion
            string colName = "";
            int dividend = column + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                colName = Convert.ToChar('A' + modulo) + colName;
                dividend = (dividend - modulo) / 26;
            }

            // Row conversion (Excel rows are 1‑based)
            return $"{colName}{row + 1}";
        }
    }
}
