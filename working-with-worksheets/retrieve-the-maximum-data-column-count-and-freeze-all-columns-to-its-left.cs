using System;
using System.IO;
using Aspose.Cells;

namespace FreezeColumnsToMaxData
{
    class Program
    {
        /// <summary>
        /// Retrieves the maximum data column index in the first worksheet of the workbook,
        /// then freezes all columns to its left (including that column).
        /// The modified workbook is saved as a new file.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – path to the source Excel file.
        /// If omitted, a sample workbook is created in‑memory.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                string sourcePath;

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    sourcePath = args[0];
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                else
                {
                    // No valid input file – create a simple workbook with sample data
                    sourcePath = "SampleInput.xlsx";
                    workbook = CreateSampleWorkbook(sourcePath);
                    Console.WriteLine($"No valid input file supplied. Created sample workbook \"{sourcePath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Work with the first worksheet (you can extend this to all sheets)
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // MaxDataColumn returns a zero‑based index of the rightmost column that contains data.
                int maxDataColumnIndex = cells.MaxDataColumn; // -1 if the sheet is empty

                if (maxDataColumnIndex < 0)
                {
                    Console.WriteLine("The worksheet contains no data. No columns will be frozen.");
                }
                else
                {
                    // Number of columns to freeze = max index + 1 (because index is zero‑based)
                    int columnsToFreeze = maxDataColumnIndex + 1;

                    // Freeze panes:
                    // row = 0 (no rows frozen)
                    // column = columnsToFreeze (the cell where the split occurs)
                    // freezedRows = 0
                    // freezedColumns = columnsToFreeze
                    sheet.FreezePanes(0, columnsToFreeze, 0, columnsToFreeze);

                    Console.WriteLine($"Maximum data column index: {maxDataColumnIndex} (column {GetColumnName(maxDataColumnIndex)})");
                    Console.WriteLine($"Frozen first {columnsToFreeze} column(s).");
                }

                // -----------------------------------------------------------------
                // 3. Save the modified workbook
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(sourcePath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(sourcePath) + "_FrozenColumns.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with frozen columns to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with some data for demonstration purposes.
        /// </summary>
        private static Workbook CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Populate a few rows and columns with sample values
            c["A1"].PutValue("Header1");
            c["B1"].PutValue("Header2");
            c["C1"].PutValue("Header3");
            c["D1"].PutValue("Header4");

            c["A2"].PutValue(10);
            c["B2"].PutValue(20);
            c["C2"].PutValue(30);
            c["D2"].PutValue(40);

            c["A3"].PutValue(100);
            c["B3"].PutValue(200);
            c["C3"].PutValue(300);
            // Note: column D row 3 left empty to illustrate that MaxDataColumn still points to D (index 3)

            wb.Save(filePath, SaveFormat.Xlsx);
            return wb;
        }

        /// <summary>
        /// Converts a zero‑based column index to its Excel column name (e.g., 0 → "A").
        /// </summary>
        private static string GetColumnName(int zeroBasedIndex)
        {
            // Aspose.Cells provides a utility for this conversion.
            // The Cell class can be used to obtain the name.
            // We construct a cell reference like "A1" and extract the column part.
            string cellRef = CellsHelper.CellIndexToName(zeroBasedIndex, 0); // row = 0 (A1, B1, …)
            // Remove the row number (which is always "1" here)
            return cellRef.TrimEnd('1');
        }
    }
}