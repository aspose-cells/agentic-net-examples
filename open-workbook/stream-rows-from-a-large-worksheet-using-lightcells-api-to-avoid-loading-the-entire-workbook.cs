// Title: How to stream rows from a massive Excel worksheet using Aspose.Cells LightCells API in C#
// Common Searches: C# Aspose.Cells LightCells streaming rows from large worksheet without loading entire workbook | memory‑efficient saving of large Excel files using LightCellsDataProvider in .NET | example of custom LightCellsDataProvider to copy data row by row in Aspose.Cells | how to configure XlsSaveOptions with LightCells for incremental workbook writing | stream Excel rows to a new workbook using Aspose.Cells LightCells API
// Tags: LightCellsDataProvider row-by-row streaming | Aspose.Cells memory‑optimized workbook save | C# streaming large Excel worksheet | XlsSaveOptions LightCells configuration | custom LightCells provider for data copy

using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsStreamingDemo
{
    // Custom LightCellsDataProvider that streams rows from a source worksheet
    // and writes them to the target workbook during saving.
    // Demonstrates a custom StreamingLightCellsDataProvider that reads rows and cells from a source worksheet and writes them to a target workbook during LightCells saving, enabling row‑by‑row streaming of a massive Excel file in C# without loading the entire workbook into memory. The example shows generating a large source workbook, setting XlsSaveOptions with the provider, saving the streamed target workbook, and verifying the output.
    public class StreamingLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Worksheet _sourceWorksheet;
        private readonly int _maxRow;
        private readonly int _maxColumn;

        private int _currentRow = -1;
        private int _currentColumn = -1;

        public StreamingLightCellsDataProvider(Worksheet sourceWorksheet)
        {
            _sourceWorksheet = sourceWorksheet ?? throw new ArgumentNullException(nameof(sourceWorksheet));
            // Determine the used range in the source worksheet
            _maxRow = sourceWorksheet.Cells.MaxDataRow;
            _maxColumn = sourceWorksheet.Cells.MaxDataColumn;
        }

        // Indicates whether string values should be gathered (required for LightCells)
        public bool IsGatherString()
        {
            return true;
        }

        // Called before processing a sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // We only have one sheet in this demo.
            return sheetIndex == 0;
        }

        // Called before processing a new row.
        public void StartRow(Row row)
        {
            // Reset column index for the new row.
            _currentColumn = -1;
        }

        // Called before processing a new cell. The 'cell' parameter belongs to the
        // target workbook that is being saved. We copy the value from the source.
        public void StartCell(Cell cell)
        {
            int targetRow = cell.Row;
            int targetColumn = cell.Column;

            // Copy the value from the source worksheet cell at the same position.
            // If the source cell is empty, we simply leave the target cell empty.
            Cell sourceCell = _sourceWorksheet.Cells[targetRow, targetColumn];
            if (sourceCell != null && sourceCell.Value != null)
            {
                cell.PutValue(sourceCell.Value);
            }
        }

        // Returns the next row index to be processed.
        // Return -1 when there are no more rows.
        public int NextRow()
        {
            _currentRow++;
            if (_currentRow > _maxRow)
                return -1; // No more rows
            return _currentRow;
        }

        // Returns the next column index to be processed within the current row.
        // Return -1 when there are no more columns in the current row.
        public int NextCell()
        {
            _currentColumn++;
            if (_currentColumn > _maxColumn)
                return -1; // No more cells in this row
            return _currentColumn;
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // Step 1: Create a large source workbook (simulating a huge file)
                // -----------------------------------------------------------------
                const int totalRows = 200_000;   // Adjust as needed for testing
                const int totalColumns = 10;

                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

                Console.WriteLine("Generating large source worksheet...");
                for (int row = 0; row < totalRows; row++)
                {
                    for (int col = 0; col < totalColumns; col++)
                    {
                        sourceSheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }

                    // Optional: display progress every 50,000 rows
                    if ((row + 1) % 50_000 == 0)
                        Console.WriteLine($"  Populated {row + 1} rows...");
                }

                // Save the source workbook to a temporary file (optional, just for demo)
                string sourcePath = Path.Combine(Path.GetTempPath(), "LargeSource.xlsx");
                sourceWorkbook.Save(sourcePath, SaveFormat.Xlsx);
                Console.WriteLine($"Source workbook saved to: {sourcePath}");

                // -----------------------------------------------------------------
                // Step 2: Stream rows from the source worksheet using LightCells
                // -----------------------------------------------------------------
                // Load the source workbook (only the metadata is needed; the data
                // will be accessed row‑by‑row by the provider).
                Workbook loadedSource = new Workbook(sourcePath);
                Worksheet loadedSourceSheet = loadedSource.Worksheets[0];

                // Create a new empty workbook that will receive the streamed data.
                Workbook targetWorkbook = new Workbook();

                // Configure LightCells save options.
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    // Enable LightCells mode by assigning our custom provider.
                    LightCellsDataProvider = new StreamingLightCellsDataProvider(loadedSourceSheet)
                };

                // Save the target workbook. LightCells will invoke the provider,
                // which streams each row from the source without loading the whole
                // target workbook into memory.
                string targetPath = Path.Combine(Path.GetTempPath(), "StreamedOutput.xls");
                targetWorkbook.Save(targetPath, saveOptions);

                Console.WriteLine($"Target workbook saved (streamed) to: {targetPath}");

                // -----------------------------------------------------------------
                // Step 3: Verify a few rows from the streamed workbook (optional)
                // -----------------------------------------------------------------
                Workbook verificationWorkbook = new Workbook(targetPath);
                Worksheet verificationSheet = verificationWorkbook.Worksheets[0];

                Console.WriteLine("Verifying a few rows from the streamed workbook:");
                for (int i = 0; i < 5; i++)
                {
                    Console.WriteLine($"Row {i + 1} Col 1 = {verificationSheet.Cells[i, 0].StringValue}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
