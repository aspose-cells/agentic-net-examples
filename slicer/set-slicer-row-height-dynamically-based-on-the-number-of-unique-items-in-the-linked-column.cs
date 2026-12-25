using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;   // Required for Slicer class

namespace SlicerRowHeightDynamic
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Create a sample workbook if the input file does not exist.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Assume slicer is on the first sheet.

                // ------------------------------------------------------------
                // 1. Determine the column that the slicer is linked to.
                //    For this example we assume the slicer is linked to column A (index 0).
                // ------------------------------------------------------------
                int linkedColumnIndex = 0; // Column A

                // ------------------------------------------------------------
                // 2. Count the number of unique items in the linked column.
                // ------------------------------------------------------------
                int uniqueCount = GetUniqueItemCount(worksheet, linkedColumnIndex);
                Console.WriteLine($"Unique items in column {CellIndexToName(linkedColumnIndex)}: {uniqueCount}");

                // ------------------------------------------------------------
                // 3. Locate the slicer (if any). If no slicer exists, skip height adjustment.
                // ------------------------------------------------------------
                if (worksheet.Slicers.Count > 0)
                {
                    // Use the first slicer found.
                    Slicer slicer = worksheet.Slicers[0];
                    Console.WriteLine($"Found slicer named '{slicer.Name}'.");

                    // ------------------------------------------------------------
                    // 4. Adjust the slicer height based on the unique item count.
                    //    Each slicer item row is roughly 20 points high; you can adjust this factor.
                    // ------------------------------------------------------------
                    const double rowHeight = 20.0; // points per item (default Excel slicer item height)
                    double newHeight = uniqueCount * rowHeight;

                    // Ensure the height is within allowed limits (0 - 409.5 points)
                    newHeight = Math.Max(0, Math.Min(409.5, newHeight));

                    slicer.Height = newHeight;
                    Console.WriteLine($"Slicer height set to {newHeight} points ({uniqueCount} items * {rowHeight} pt).");
                }
                else
                {
                    Console.WriteLine("No slicer found on the worksheet. Skipping height adjustment.");
                }

                // ------------------------------------------------------------
                // 5. Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated slicer height to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Counts the number of distinct values in a given column of a worksheet.
        /// </summary>
        private static int GetUniqueItemCount(Worksheet sheet, int columnIndex)
        {
            var uniqueValues = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Cells cells = sheet.Cells;

            int firstRow = cells.MinDataRow;
            int lastRow = cells.MaxDataRow;

            if (firstRow < 0 || lastRow < 0)
                return 0;

            for (int row = firstRow; row <= lastRow; row++)
            {
                Cell cell = cells[row, columnIndex];
                if (cell != null && cell.Type != CellValueType.IsNull)
                {
                    string value = cell.StringValue?.Trim();
                    if (!string.IsNullOrEmpty(value))
                        uniqueValues.Add(value);
                }
            }

            return uniqueValues.Count;
        }

        /// <summary>
        /// Converts a zero‑based column index to its Excel column name (e.g., 0 → "A").
        /// </summary>
        private static string CellIndexToName(int columnIndex)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string name = string.Empty;
            int dividend = columnIndex + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                name = letters[modulo] + name;
                dividend = (dividend - modulo) / 26;
            }

            return name;
        }

        /// <summary>
        /// Creates a simple workbook with sample data.
        /// This method is only used when the input file does not exist.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            var wb = new Workbook();
            var ws = wb.Worksheets[0];

            // Sample header
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");

            // Sample data with duplicate categories
            string[] categories = { "Fruit", "Vegetable", "Fruit", "Meat", "Vegetable", "Dairy", "Fruit" };
            double[] values = { 10, 20, 15, 30, 25, 12, 8 };

            for (int i = 0; i < categories.Length; i++)
            {
                ws.Cells[i + 1, 0].PutValue(categories[i]); // Column A
                ws.Cells[i + 1, 1].PutValue(values[i]);    // Column B
            }

            // Save the workbook (no slicer is added in the sample).
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}