using System;
using Aspose.Cells;

namespace LightCellsSaveDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            const string outputPath = "StaticData_LightCells.xls";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and fill it with static data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate 10,000 rows with two columns of static data
                for (int row = 0; row < 10000; row++)
                {
                    cells[row, 0].PutValue($"Item {row + 1}");
                    cells[row, 1].PutValue(row * 1.1);
                }

                // -----------------------------------------------------------------
                // 2. Disable automatic calculation – the workbook contains only static data
                // -----------------------------------------------------------------
                // Note: In some versions the property may not be available; if so, this step can be omitted.
                // workbook.Settings.EnableFormulaCalculation = false;

                // -----------------------------------------------------------------
                // 3. Prepare LightCells save options
                // -----------------------------------------------------------------
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    // Attach the custom LightCells data provider that streams the data
                    // directly to the file without building the full in‑memory model.
                    LightCellsDataProvider = new CustomLightCellsDataProvider(workbook)
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook using LightCells mode
                // -----------------------------------------------------------------
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}' using LightCells API.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }

    /// <summary>
    /// Custom LightCellsDataProvider implementation that streams the data
    /// from an existing Workbook to the LightCells writer.
    /// </summary>
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Workbook _sourceWorkbook;
        private Worksheet? _currentSheet;
        private Cells? _currentCells;
        private int _maxRow;
        private int _maxColumn;
        private int _currentRow = -1;
        private int _currentColumn = -1;

        public CustomLightCellsDataProvider(Workbook sourceWorkbook)
        {
            _sourceWorkbook = sourceWorkbook ?? throw new ArgumentNullException(nameof(sourceWorkbook));
        }

        // LightCells calls this for each sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            _currentSheet = _sourceWorkbook.Worksheets[sheetIndex];
            _currentCells = _currentSheet.Cells;
            _maxRow = _currentCells.MaxDataRow;
            _maxColumn = _currentCells.MaxDataColumn;
            _currentRow = -1; // reset row pointer for the new sheet
            return true;
        }

        // Called when a new row is about to be written.
        public void StartRow(Row row)
        {
            // No special handling required for static data.
        }

        // Return the next row index to be processed, or -1 when finished.
        public int NextRow()
        {
            _currentRow++;
            if (_currentRow > _maxRow)
                return -1; // No more rows
            _currentColumn = -1; // reset column pointer for the new row
            return _currentRow;
        }

        // Return the next column index within the current row, or -1 when the row ends.
        public int NextCell()
        {
            _currentColumn++;
            if (_currentColumn > _maxColumn)
                return -1; // End of columns for this row
            return _currentColumn;
        }

        // Called for each cell that LightCells is about to write.
        public void StartCell(Cell cell)
        {
            // Retrieve the source cell from the original workbook.
            if (_currentCells == null) return;

            Cell src = _currentCells[_currentRow, _currentColumn];
            if (src != null && src.Type != CellValueType.IsNull)
            {
                // Copy the value.
                cell.PutValue(src.Value);

                // Optionally copy the style (fonts, colors, etc.).
                cell.SetStyle(src.GetStyle());
            }
        }

        // Indicates whether the provider wants string values gathered as they are.
        public bool IsGatherString()
        {
            // Returning true lets LightCells gather string data efficiently.
            return true;
        }
    }
}