// Title: Filter rows with "Active" in column C using LightCells in Aspose.Cells for .NET and save to a new worksheet
// Common Searches: Aspose.Cells LightCells filter rows where column C equals Active in C# | stream large Excel file and extract rows with status Active using LightCellsDataProvider | C# write only selected rows to a new workbook with Aspose.Cells LightCells mode | implement custom LightCellsDataProvider to copy matching rows in Aspose.Cells | filter Excel rows by column value while saving with LightCells in .NET
// Tags: LightCellsDataProvider row streaming | Aspose.Cells large workbook filtering | C# filter rows by column value | write selected rows to new worksheet | Active status Excel extraction

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace LightCellsFilterExample
{
    // The example loads a potentially large workbook, scans each row for the value "Active" in column C, collects matching rows, and uses a custom LightCellsDataProvider to stream only those rows into a new workbook saved with LightCells mode.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "filtered_output.xls";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the source workbook (may be large)
                Workbook sourceWorkbook = new Workbook(inputPath);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                Cells sourceCells = sourceSheet.Cells;

                // Determine the used range
                int maxRow = sourceCells.MaxDataRow;
                int maxCol = sourceCells.MaxDataColumn;

                // Collect rows where column C (index 2) equals "Active"
                List<object[]> matchingRows = new List<object[]>();

                for (int row = 0; row <= maxRow; row++)
                {
                    string status = sourceCells[row, 2].StringValue?.Trim();
                    if (string.Equals(status, "Active", StringComparison.OrdinalIgnoreCase))
                    {
                        object[] rowValues = new object[maxCol + 1];
                        for (int col = 0; col <= maxCol; col++)
                        {
                            rowValues[col] = sourceCells[row, col].Value;
                        }
                        matchingRows.Add(rowValues);
                    }
                }

                Console.WriteLine($"Found {matchingRows.Count} rows with column C = \"Active\".");

                // Create a new workbook that will receive the filtered rows
                Workbook targetWorkbook = new Workbook(); // contains a default sheet

                // Prepare LightCells save options with a custom data provider
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    LightCellsDataProvider = new MatchingRowsProvider(matchingRows)
                };

                // Save the target workbook using LightCells mode
                targetWorkbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Filtered data saved to \"{outputPath}\" using LightCells streaming.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }

    // Custom LightCells data provider that streams only the matching rows
    public class MatchingRowsProvider : LightCellsDataProvider
    {
        private readonly List<object[]> _rows;
        private int _currentRowIndex = -1;   // Index of the row being processed
        private int _currentColIndex = -1;   // Index of the column being processed within the current row

        public MatchingRowsProvider(List<object[]> rows)
        {
            _rows = rows ?? throw new ArgumentNullException(nameof(rows));
        }

        // Called once for each sheet that will be saved.
        public bool StartSheet(int sheetIndex)
        {
            // We only have one sheet (index 0) in the target workbook.
            return sheetIndex == 0;
        }

        // Called before a new row is processed.
        public void StartRow(Row row)
        {
            _currentColIndex = -1; // Reset column index for the new row.
        }

        // Determines whether string values should be gathered as a whole.
        public bool IsGatherString()
        {
            // Returning true lets Aspose.Cells handle string values efficiently.
            return true;
        }

        // Returns the number of cells to be processed in the next row.
        public int NextRow()
        {
            _currentRowIndex++;
            if (_currentRowIndex < _rows.Count)
            {
                // Number of columns in this row (all rows have the same column count).
                return _rows[_currentRowIndex].Length;
            }
            // No more rows to write.
            return 0;
        }

        // Returns the number of cells to be processed in the current row after the current cell.
        public int NextCell()
        {
            _currentColIndex++;
            if (_currentRowIndex < _rows.Count &&
                _currentColIndex < _rows[_currentRowIndex].Length)
            {
                // Continue to the next cell.
                return 1;
            }
            // End of the current row.
            return 0;
        }

        // Called for each cell that will be written; we set the cell's value here.
        public void StartCell(Cell cell)
        {
            if (_currentRowIndex < _rows.Count &&
                _currentColIndex < _rows[_currentRowIndex].Length)
            {
                object value = _rows[_currentRowIndex][_currentColIndex];
                // PutValue handles nulls, numbers, strings, dates, etc.
                cell.PutValue(value);
            }
        }
    }
}
