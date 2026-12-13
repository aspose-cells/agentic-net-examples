// Title: C# example: Using Aspose.Cells LightCells with a row‑major LightCellsDataProvider to improve cache performance on large Excel workbooks
// Common Searches: how to set up a row‑major LightCellsDataProvider in Aspose.Cells for C# | Aspose.Cells LightCells cache optimization for large XLSX files in .NET | C# read large Excel workbook using LightCells row‑major traversal | custom LightCellsDataProvider example for row‑first iteration in Aspose.Cells | improve performance of saving large workbooks with LightCells row major order C#
// Tags: Aspose.Cells LightCells row-major provider | C# LightCells cache optimization | large workbook processing with LightCells | custom LightCellsDataProvider implementation | row‑first cell iteration Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsRowMajorDemo
{
    // The sample creates or loads a large Excel workbook, configures XlsSaveOptions.LightCellsDataProvider with a custom RowMajorLightCellsDataProvider that iterates rows first and then cells, and saves the file using LightCells mode. This demonstrates how to process cells in row‑major order to maximize cache utilization and speed up handling of massive workbooks in C#.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook (large file). If it does not exist, create a sample one.
                string inputPath = "large_input.xlsx";
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine("Input file not found. Creating a sample large workbook...");
                    CreateSampleWorkbook(inputPath, 20000, 20); // 20,000 rows × 20 columns
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook (this is the large file read operation)
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Configure LightCells with a custom provider that iterates in row‑major order
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                saveOptions.LightCellsDataProvider = new RowMajorLightCellsDataProvider(sheet);

                // Save the workbook using LightCells mode (the provider will be invoked during saving)
                string outputPath = "output_lightcells.xls";
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved with LightCells (row‑major) to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void CreateSampleWorkbook(string path, int rows, int columns)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < columns; c++)
                {
                    cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                }
            }

            wb.Save(path, SaveFormat.Xlsx);
        }
    }

    /// <summary>
    /// Custom LightCellsDataProvider that processes cells in row‑major order.
    /// It walks through each row sequentially and within each row processes each column sequentially.
    /// </summary>
    public class RowMajorLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Worksheet _worksheet;
        private readonly int _maxRow;
        private readonly int _maxCol;

        private int _currentRow = -1;   // -1 indicates that we haven't started the first row yet
        private int _currentCol = -1;   // column index within the current row

        public RowMajorLightCellsDataProvider(Worksheet worksheet)
        {
            _worksheet = worksheet ?? throw new ArgumentNullException(nameof(worksheet));
            // Determine the last used row/column (0‑based). If the sheet is empty, both are 0.
            _maxRow = worksheet.Cells.MaxDataRow;
            _maxCol = worksheet.Cells.MaxDataColumn;
        }

        // Indicates whether string values should be gathered (required for LightCells mode)
        public bool IsGatherString()
        {
            return true;
        }

        // Called at the start of each sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // We only have one sheet in this demo, but returning true for any sheet is safe.
            return true;
        }

        // Called at the start of each row. Reset column index for the new row.
        public void StartRow(Row row)
        {
            // No special per‑row initialization needed.
        }

        // Called for each cell that LightCells decides to process.
        public void StartCell(Cell cell)
        {
            // Access the cell value to simulate processing.
            // No modification is performed; this is purely a read‑through.
            var value = cell.Value;
            // Optionally, you could add custom logic here (e.g., transformation, logging).
        }

        // Determines how many rows to skip before the next row is processed.
        // Returning 1 moves to the next row; returning -1 signals completion.
        public int NextRow()
        {
            if (_currentRow >= _maxRow)
            {
                // All rows have been processed.
                return -1;
            }

            _currentRow++;
            _currentCol = -1; // Reset column index for the new row.
            return 1; // Process this row.
        }

        // Determines how many cells to skip before the next cell is processed within the current row.
        // Returning 1 moves to the next cell; returning -1 signals end of the current row.
        public int NextCell()
        {
            if (_currentRow > _maxRow)
            {
                // No active row.
                return -1;
            }

            if (_currentCol < _maxCol)
            {
                _currentCol++;
                return 1; // Process this cell.
            }
            else
            {
                // End of columns for the current row.
                return -1;
            }
        }
    }
}
