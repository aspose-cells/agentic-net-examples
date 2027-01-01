// Title: Generate a 100,000‑row Excel workbook with Aspose.Cells LightCells API and load it using LoadOptions in C# while keeping memory usage low
// Common Searches: C# Aspose.Cells LightCells example for creating a 100k row Excel file with minimal memory | How to open a workbook saved with LightCellsDataProvider using LoadOptions in .NET | Streaming large datasets to XLS with Aspose.Cells LightCellsDataProvider in C# | Low‑memory Excel generation using XlsSaveOptions LightCells mode | Implementing a custom LightCellsDataProvider for massive Excel files in C#
// Tags: Aspose.Cells LightCells streaming large dataset | C# low‑memory Excel generation with LightCells | XlsSaveOptions LightCells mode | LoadOptions memory‑efficient workbook loading | custom LightCellsDataProvider implementation

using System;
using Aspose.Cells;

namespace LightCellsDemo
{
    // Custom LightCellsDataProvider that generates data on‑the‑fly.
    // This avoids keeping the entire dataset in memory.
    // This C# example demonstrates how to create a 100,000‑row, 5‑column Excel workbook using Aspose.Cells LightCellsDataProvider to stream cell values directly to an XLS file, thereby avoiding large in‑memory data structures. The workbook is saved with XlsSaveOptions configured for LightCells mode, then reopened with LoadOptions to illustrate low‑memory loading, and sample cell values are printed to verify the result.
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly int _totalRows;
        private readonly int _totalCols;
        private int _currentRow = -1;
        private int _currentCol = -1;

        public CustomLightCellsDataProvider(int totalRows, int totalCols)
        {
            _totalRows = totalRows;
            _totalCols = totalCols;
        }

        // Indicates that string values should be gathered.
        public bool IsGatherString()
        {
            return true;
        }

        // Called once for each sheet that will be processed.
        // Return true for the first sheet, false otherwise.
        public bool StartSheet(int sheetIndex)
        {
            return sheetIndex == 0;
        }

        // Called at the beginning of each row that will be processed.
        public void StartRow(Row row)
        {
            _currentRow++;
            _currentCol = -1; // reset column counter for the new row
        }

        // Determines whether another row should be processed.
        // Return 1 to process the next row, -1 when all rows are done.
        public int NextRow()
        {
            return (_currentRow + 1 < _totalRows) ? 1 : -1;
        }

        // Determines whether another cell in the current row should be processed.
        // Return 1 to process the next cell, -1 when the row is finished.
        public int NextCell()
        {
            return (_currentCol + 1 < _totalCols) ? 1 : -1;
        }

        // Called for each cell that will be written.
        public void StartCell(Cell cell)
        {
            _currentCol++;
            // Example value: "R12345C3"
            cell.PutValue($"R{_currentRow + 1}C{_currentCol + 1}");
        }
    }

    class Program
    {
        static void Main()
        {
            const int rows = 100_000;   // Simulate a large dataset
            const int cols = 5;
            const string outputFile = "LargeDataset.xls";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create an empty workbook – we will fill it using LightCells.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // -----------------------------------------------------------------
                // 2. Configure LightCells save options.
                //    The LightCellsDataProvider streams data directly to the file,
                //    so the whole dataset never resides in memory.
                // -----------------------------------------------------------------
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                saveOptions.LightCellsDataProvider = new CustomLightCellsDataProvider(rows, cols);
                // Optional: disable features that would increase memory usage.
                saveOptions.MatchColor = false;

                // -----------------------------------------------------------------
                // 3. Save the workbook using LightCells mode.
                // -----------------------------------------------------------------
                workbook.Save(outputFile, saveOptions);
                Console.WriteLine($"Workbook saved to \"{outputFile}\" using LightCells mode.");

                // -----------------------------------------------------------------
                // 4. Load the saved workbook with LoadOptions.
                //    LoadOptions can be tuned for low‑memory scenarios (e.g.,
                //    setting MemorySetting, but the default constructor already
                //    avoids loading unnecessary parts of the file).
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions();
                Workbook loadedWorkbook = new Workbook(outputFile, loadOptions);
                Console.WriteLine("Workbook loaded successfully with LoadOptions.");

                // -----------------------------------------------------------------
                // 5. Verify a few cells to demonstrate that data was written.
                // -----------------------------------------------------------------
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                Console.WriteLine("Sample values from the first row:");
                for (int c = 0; c < Math.Min(cols, 5); c++)
                {
                    Console.WriteLine($"  Cell {CellIndexToName(0, c)} = {loadedSheet.Cells[0, c].StringValue}");
                }
            }
            catch (Exception ex)
            {
                // Do not hide failures – report them clearly.
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        // Helper to convert zero‑based row/column indexes to Excel cell names (e.g., A1).
        private static string CellIndexToName(int row, int column)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string colName = "";
            int dividend = column + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                colName = letters[modulo] + colName;
                dividend = (dividend - modulo) / 26;
            }
            return $"{colName}{row + 1}";
        }
    }
}
