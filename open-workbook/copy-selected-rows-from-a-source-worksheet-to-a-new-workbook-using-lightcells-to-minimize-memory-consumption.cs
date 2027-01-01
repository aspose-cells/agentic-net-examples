// Title: Copy specific rows from an Excel worksheet to a new workbook using Aspose.Cells LightCells in C#
// Common Searches: Aspose.Cells C# copy selected rows to new workbook with low memory usage | How to use LightCellsDataProvider to export only certain rows in .NET | C# extract rows 2,4,6 from a large Excel file using LightCells | Save selected rows to an .xls file with Aspose.Cells LightCells mode | Memory‑efficient row copying with Aspose.Cells LightCellsDataProvider
// Tags: LightCellsDataProvider row extraction | copy selected rows Aspose.Cells | low‑memory Excel row export C# | custom LightCells provider for row copy | XlsSaveOptions LightCells mode

using System;
using Aspose.Cells;

namespace LightCellsRowCopyDemo
{
    // The example loads a source workbook, defines an array of zero‑based row indices to copy, and creates a target workbook saved with XlsSaveOptions using a custom LightCellsDataProvider. The provider streams only the specified rows and their cells to the output file, dramatically reducing memory consumption during the copy operation.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (replace with an actual file path)
            const string sourcePath = "source.xlsx";

            // Path for the output workbook that will contain the selected rows
            const string outputPath = "selected_rows.xls";

            // Define the zero‑based row indices that should be copied.
            // Example: copy rows 2, 4 and 6 (i.e., Excel rows 3,5,7)
            int[] rowsToCopy = new int[] { 2, 4, 6 };

            try
            {
                // Load the source workbook normally (this may be large, but we only keep it in memory briefly)
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

                // Create a new (empty) workbook that will receive the copied rows.
                // The default workbook already contains one empty worksheet.
                Workbook targetWorkbook = new Workbook();

                // Prepare LightCells save options and attach a custom data provider.
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                saveOptions.LightCellsDataProvider = new SelectedRowsLightCellsDataProvider(sourceSheet, rowsToCopy);

                // Save the target workbook using LightCells mode – this triggers the provider.
                targetWorkbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Selected rows have been copied to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }

    internal class SelectedRowsLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Worksheet _sourceSheet;
        private readonly int[] _rowsToCopy;          // Sorted list of source row indices to copy
        private int _currentRowIndex = -1;           // Index inside _rowsToCopy
        private int _maxColumn;                      // Highest column index that contains data in the source sheet
        private int _currentColumn = -1;             // Column pointer for the current row

        public SelectedRowsLightCellsDataProvider(Worksheet sourceSheet, int[] rowsToCopy)
        {
            _sourceSheet = sourceSheet ?? throw new ArgumentNullException(nameof(sourceSheet));
            if (rowsToCopy == null || rowsToCopy.Length == 0)
                throw new ArgumentException("rowsToCopy must contain at least one row index.", nameof(rowsToCopy));

            // Ensure the row list is sorted so that we can process them sequentially.
            _rowsToCopy = (int[])rowsToCopy.Clone();
            Array.Sort(_rowsToCopy);

            // Determine the last column that has data in the source sheet.
            _maxColumn = _sourceSheet.Cells.MaxColumn;
        }

        // Called once for each sheet that will be saved. We have only one sheet.
        public bool StartSheet(int sheetIndex)
        {
            // Process only the first (and only) sheet of the target workbook.
            return sheetIndex == 0;
        }

        // Called when a new row is about to be written.
        public void StartRow(Row row)
        {
            // Reset column pointer for the new row.
            _currentColumn = -1;
        }

        // Called for each cell that will be written.
        public void StartCell(Cell cell)
        {
            // The target row corresponds to the next entry in _rowsToCopy.
            int sourceRow = _rowsToCopy[_currentRowIndex];
            int sourceColumn = cell.Column; // Column index is the same in source and target.

            Cell sourceCell = _sourceSheet.Cells[sourceRow, sourceColumn];

            // Copy the value.
            cell.PutValue(sourceCell.Value);

            // Optionally copy the style (commented out for performance; uncomment if needed).
            // cell.SetStyle(sourceCell.GetStyle());
        }

        // Determines how many rows to skip before the next row is processed.
        // Returning 0 means the next row is processed immediately.
        // Returning -1 signals that there are no more rows.
        public int NextRow()
        {
            _currentRowIndex++;

            if (_currentRowIndex >= _rowsToCopy.Length)
                return -1; // No more rows to process.

            // No row skipping – rows are written consecutively in the target sheet.
            return 0;
        }

        // Determines how many cells to skip before the next cell is processed.
        // We process every column from 0 to _maxColumn.
        // Returning 0 processes the next cell immediately.
        // Returning -1 ends the cell iteration for the current row.
        public int NextCell()
        {
            _currentColumn++;

            if (_currentColumn > _maxColumn)
            {
                // End of columns for this row.
                return -1;
            }

            // Process the next cell without skipping.
            return 0;
        }

        // Indicates whether string values should be gathered (required for LightCells).
        public bool IsGatherString()
        {
            return true;
        }
    }
}
