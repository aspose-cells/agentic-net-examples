using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace LightCellsCsvExport
{
    // Custom LightCells data provider that streams cell values from an existing workbook
    // to the saving process without loading the entire model into memory.
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Worksheet _sourceWorksheet;
        private readonly int _maxRow;
        private readonly int _maxColumn;

        private int _currentRow = -1;
        private int _currentColumn = -1;

        public CustomLightCellsDataProvider(Workbook sourceWorkbook)
        {
            // Work with the first worksheet only for this demo.
            _sourceWorksheet = sourceWorkbook.Worksheets[0];
            // Determine the used range to know when to stop.
            var maxRow = _sourceWorksheet.Cells.MaxDataRow;
            var maxCol = _sourceWorksheet.Cells.MaxDataColumn;
            _maxRow = maxRow + 1;       // rows are zero‑based
            _maxColumn = maxCol + 1;    // columns are zero‑based
        }

        // Called before processing a sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // Process only the first sheet.
            return sheetIndex == 0;
        }

        // Called before processing a new row.
        public void StartRow(Row row)
        {
            _currentColumn = -1; // reset column index for the new row
        }

        // Called after a row has been processed. Return 1 to continue, 0 to stop.
        public int NextRow()
        {
            _currentRow++;
            return _currentRow < _maxRow ? 1 : 0;
        }

        // Called before processing a new cell.
        public void StartCell(Cell cell)
        {
            // Copy the value from the source worksheet cell to the destination cell.
            var srcCell = _sourceWorksheet.Cells[_currentRow, _currentColumn];
            // Preserve the original value type (string, number, date, etc.).
            cell.PutValue(srcCell.Value);
        }

        // Called after a cell has been processed. Return 1 to continue, 0 to stop.
        public int NextCell()
        {
            _currentColumn++;
            return _currentColumn < _maxColumn ? 1 : 0;
        }

        // Indicates whether string values should be gathered as strings.
        public bool IsGatherString()
        {
            return true;
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // Input workbook (any format supported by Aspose.Cells)
                const string inputFile = "input.xlsx";
                // Output CSV file
                const string outputFile = "output.csv";

                // Load the source workbook. In a real‑world scenario you could use
                // LoadOptions with LightCells mode to avoid loading the full model,
                // but for this demonstration we load it normally.
                var sourceWorkbook = new Workbook(inputFile);

                // Configure TxtSaveOptions for CSV output.
                var saveOptions = new TxtSaveOptions
                {
                    Encoding = Encoding.UTF8,
                    // The separator property defines the delimiter used in the CSV.
                    // If the property is not available in the version you use,
                    // the default separator (comma) will be applied.
                    Separator = ',',
                    // Attach the custom LightCells data provider.
                    LightCellsDataProvider = new CustomLightCellsDataProvider(sourceWorkbook)
                };

                // Save the workbook using LightCells mode directly to a memory stream.
                using (var memoryStream = new MemoryStream())
                {
                    sourceWorkbook.Save(memoryStream, saveOptions);
                    // Write the CSV content to the target file.
                    File.WriteAllBytes(outputFile, memoryStream.ToArray());
                }

                Console.WriteLine($"Workbook has been exported to CSV successfully: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during export: {ex.Message}");
            }
        }
    }
}