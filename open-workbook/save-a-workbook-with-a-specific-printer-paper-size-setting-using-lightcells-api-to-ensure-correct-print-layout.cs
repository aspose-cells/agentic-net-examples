using System;
using Aspose.Cells;

namespace LightCellsPaperSizeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook and fill it with sample data
            Workbook sourceWorkbook = new Workbook();
            Worksheet sheet = sourceWorkbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(10);
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(20);
            cells["A4"].PutValue("Total");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Set the desired printer paper size for the workbook (A4 in this example)
            sourceWorkbook.Settings.PaperSize = PaperSizeType.PaperA4;
            // Also set the page setup of the first worksheet to ensure consistency
            sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;

            // Prepare LightCells save options
            XlsSaveOptions saveOptions = new XlsSaveOptions
            {
                // Assign a custom LightCellsDataProvider that streams the workbook data
                LightCellsDataProvider = new SimpleLightCellsDataProvider(sourceWorkbook)
            };

            // Save the workbook using LightCells mode
            string outputPath = "LightCellsPaperSizeDemo.xls";
            sourceWorkbook.Save(outputPath, saveOptions);

            Console.WriteLine($"Workbook saved to '{outputPath}' with paper size set to A4 using LightCells API.");
        }
    }

    /// <summary>
    /// Simple implementation of LightCellsDataProvider that streams data from an existing workbook.
    /// This provider iterates through all sheets, rows, and cells, copying values and styles.
    /// </summary>
    public class SimpleLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Workbook _sourceWorkbook;
        private int _currentSheetIndex;

        public SimpleLightCellsDataProvider(Workbook sourceWorkbook)
        {
            _sourceWorkbook = sourceWorkbook ?? throw new ArgumentNullException(nameof(sourceWorkbook));
        }

        // Called at the beginning of each sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            _currentSheetIndex = sheetIndex;
            // Ensure the sheet exists in the source workbook
            return sheetIndex >= 0 && sheetIndex < _sourceWorkbook.Worksheets.Count;
        }

        // Called at the beginning of each row. No special handling needed.
        public void StartRow(Row row) { }

        // Called for each cell that needs to be processed.
        public void StartCell(Cell cell)
        {
            // Retrieve the corresponding source cell
            Cell srcCell = _sourceWorkbook.Worksheets[_currentSheetIndex].Cells[cell.Row, cell.Column];

            // Copy the value
            if (srcCell.Type != CellValueType.IsNull)
            {
                cell.PutValue(srcCell.Value);
            }

            // Copy the style (optional but keeps appearance)
            cell.SetStyle(srcCell.GetStyle());
        }

        // Return -1 to indicate that all rows should be processed.
        public int NextRow()
        {
            return -1; // Process all rows
        }

        // Return -1 to indicate that all cells in a row should be processed.
        public int NextCell()
        {
            return -1; // Process all cells
        }

        // Indicates whether string gathering is required. Not needed for this simple copy.
        public bool IsGatherString()
        {
            return false;
        }
    }
}