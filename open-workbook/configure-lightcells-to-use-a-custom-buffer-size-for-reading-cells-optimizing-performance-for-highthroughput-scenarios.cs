using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsCustomBufferDemo
{
    // Custom LightCellsDataProvider that reads cells from a source workbook using a configurable buffer size (rows per batch)
    public class BufferedLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Workbook _sourceWorkbook;
        private readonly int _bufferSize;
        private int _currentRow;
        private int _maxRow;
        private int _maxColumn;
        private bool _sheetStarted;

        public BufferedLightCellsDataProvider(Workbook sourceWorkbook, int bufferSize)
        {
            if (sourceWorkbook == null) throw new ArgumentNullException(nameof(sourceWorkbook));
            if (bufferSize <= 0) throw new ArgumentOutOfRangeException(nameof(bufferSize), "Buffer size must be greater than zero.");

            _sourceWorkbook = sourceWorkbook;
            _bufferSize = bufferSize;
            _sheetStarted = false;
        }

        // Indicates whether string values should be gathered (required for LightCells)
        public bool IsGatherString()
        {
            return true;
        }

        // Called before processing a sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // For simplicity we handle only the first worksheet of the source workbook.
            if (sheetIndex != 0) return false;

            Worksheet sourceSheet = _sourceWorkbook.Worksheets[0];
            _maxRow = sourceSheet.Cells.MaxDataRow;          // Zero‑based index of the last row containing data
            _maxColumn = sourceSheet.Cells.MaxDataColumn;    // Zero‑based index of the last column containing data
            _currentRow = 0;
            _sheetStarted = true;

            return true;
        }

        // Called before processing a new row. Return the index of the next row to process.
        public int NextRow()
        {
            if (!_sheetStarted) return -1;
            if (_currentRow > _maxRow) return -1;

            int rowToReturn = _currentRow;
            _currentRow++;

            // Log each buffer batch start
            if ((rowToReturn) % _bufferSize == 0)
            {
                Console.WriteLine($"[Buffer] Processing rows {rowToReturn} to {Math.Min(rowToReturn + _bufferSize - 1, _maxRow)}");
            }

            return rowToReturn;
        }

        // Called before processing a new cell within the current row. Return the column index of the next cell.
        public int NextCell()
        {
            // Always process up to the last column that contains data.
            return _maxColumn;
        }

        // Called when a new row starts. Allows any row‑level initialization.
        public void StartRow(Row row)
        {
            // No special per‑row initialization required for this demo.
        }

        // Called for each cell that needs to be written. Populate the cell with data from the source workbook.
        public void StartCell(Cell cell)
        {
            try
            {
                // The cell belongs to the target workbook; copy the value from the source workbook.
                Worksheet sourceSheet = _sourceWorkbook.Worksheets[0];
                Cell sourceCell = sourceSheet.Cells[cell.Row, cell.Column];

                if (sourceCell.Type != CellValueType.IsNull)
                {
                    cell.PutValue(sourceCell.Value);
                    // Preserve style if needed (optional)
                    cell.SetStyle(sourceCell.GetStyle());
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error copying cell R{cell.Row}C{cell.Column}: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a source workbook with a large amount of data.
                // ------------------------------------------------------------
                const int totalRows = 20000;
                const int totalColumns = 15;

                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

                Console.WriteLine("Generating sample data...");
                for (int row = 0; row < totalRows; row++)
                {
                    for (int col = 0; col < totalColumns; col++)
                    {
                        // Populate with a simple string that includes row/column indices.
                        sourceSheet.Cells[row, col].PutValue($"R{row}_C{col}");
                    }
                }

                // ------------------------------------------------------------
                // 2. Prepare LightCells save options with a custom buffer size.
                // ------------------------------------------------------------
                const int customBufferSize = 500; // Number of rows per buffer batch

                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    LightCellsDataProvider = new BufferedLightCellsDataProvider(sourceWorkbook, customBufferSize),
                    CheckExcelRestriction = false, // Skip length checks for speed
                    CachedFileFolder = Path.GetTempPath() // Temporary cache folder
                };

                // ------------------------------------------------------------
                // 3. Save the workbook using LightCells mode.
                // ------------------------------------------------------------
                string outputPath = "LightCellsCustomBufferOutput.xls";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                Console.WriteLine($"Saving workbook to '{outputPath}' using LightCells with buffer size {customBufferSize} rows...");
                sourceWorkbook.Save(outputPath, saveOptions);
                Console.WriteLine("Save operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}