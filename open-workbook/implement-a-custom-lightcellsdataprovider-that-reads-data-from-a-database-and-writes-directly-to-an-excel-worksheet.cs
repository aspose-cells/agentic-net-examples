// Title: How to stream a DataTable to an Excel .xls file using a custom LightCellsDataProvider in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# LightCellsDataProvider example for exporting a DataTable to XLS | write database rows directly to Excel using LightCells mode in .NET | custom LightCellsDataProvider implementation that streams DataTable without loading the whole workbook | save large DataTable to .xls with Aspose.Cells LightCells streaming | C# code sample for LightCellsDataProvider reading from a DataTable
// Tags: stream DataTable to XLS with LightCellsDataProvider | Aspose.Cells LightCells mode export options | C# custom LightCellsDataProvider for database export | XlsSaveOptions LightCellsDataProvider configuration | direct Excel write without full workbook load

using System;
using System.Data;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace LightCellsDataProviderDemo
{
    // Custom LightCellsDataProvider that streams data from a DataTable directly into the worksheet during save.
    // The example defines a DbLightCellsDataProvider that enumerates a DataTable and writes each cell value directly to a worksheet during a LightCells save operation. It demonstrates creating a DataTable, configuring XlsSaveOptions with the custom provider, and saving the workbook to 'DatabaseExport.xls' while optionally verifying the output.
    public class DbLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly DataTable _table;
        private IEnumerator<DataRow>? _enumerator;
        private DataRow? _currentRow;
        private int _fieldCount;
        private int _currentColumn;

        public DbLightCellsDataProvider(DataTable table)
        {
            _table = table ?? throw new ArgumentNullException(nameof(table));
        }

        // Called once per sheet. Return true for the first sheet only.
        public bool StartSheet(int sheetIndex)
        {
            if (sheetIndex == 0)
            {
                // Initialize enumerator for the first sheet.
                _enumerator = _table.Rows.Cast<DataRow>().GetEnumerator();
                _fieldCount = _table.Columns.Count;
                return true;
            }
            return false;
        }

        // Called at the beginning of each row.
        public void StartRow(Row row)
        {
            // Reset column index for the new row.
            _currentColumn = -1;
        }

        // Called for each cell that needs to be written.
        public void StartCell(Cell cell)
        {
            if (_currentRow == null)
                return;

            // Retrieve the value from the current row and column.
            object value = _currentRow[_currentColumn];
            // Handle DBNull values.
            if (value == DBNull.Value)
                value = null;

            cell.PutValue(value);
        }

        // Determines whether string values should be gathered for optimization.
        public bool IsGatherString()
        {
            // Enable shared string table collection.
            return true;
        }

        // Returns the next row index to process. Return -1 when there are no more rows.
        public int NextRow()
        {
            if (_enumerator == null)
                return -1;

            if (_enumerator.MoveNext())
            {
                _currentRow = _enumerator.Current;
                return 0; // Row is available.
            }

            // No more rows – clean up.
            _enumerator = null;
            _currentRow = null;
            return -1;
        }

        // Returns the next column index within the current row. Return -1 when the row is finished.
        public int NextCell()
        {
            if (_currentRow == null)
                return -1;

            if (_currentColumn + 1 < _fieldCount)
            {
                _currentColumn++;
                return _currentColumn;
            }

            // End of columns for this row.
            return -1;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Create an in‑memory DataTable and populate sample data
            // ------------------------------------------------------------
            var table = new DataTable("Sample");
            table.Columns.Add("Id", typeof(int));
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Value", typeof(double));

            table.Rows.Add(1, "Alpha", 123.45);
            table.Rows.Add(2, "Beta", 67.89);
            table.Rows.Add(3, "Gamma", 0.12);

            // ------------------------------------------------------------
            // 2. Prepare the custom LightCellsDataProvider
            // ------------------------------------------------------------
            var provider = new DbLightCellsDataProvider(table);

            // ------------------------------------------------------------
            // 3. Create a workbook (the worksheet will be filled by LightCells)
            // ------------------------------------------------------------
            var workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DatabaseExport";

            // ------------------------------------------------------------
            // 4. Configure save options to use LightCells mode
            // ------------------------------------------------------------
            var saveOptions = new XlsSaveOptions
            {
                LightCellsDataProvider = provider,
                // Folder for temporary cache files used by LightCells.
                CachedFileFolder = Path.GetTempPath()
            };

            // ------------------------------------------------------------
            // 5. Save the workbook – data will be streamed directly from the DataTable
            // ------------------------------------------------------------
            string outputPath = "DatabaseExport.xls";
            try
            {
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Error during workbook save:");
                Console.Error.WriteLine(ex);
            }

            // ------------------------------------------------------------
            // 6. Verify the saved file by loading it back (optional)
            // ------------------------------------------------------------
            try
            {
                if (File.Exists(outputPath))
                {
                    var verifyWorkbook = new Workbook(outputPath);
                    var cells = verifyWorkbook.Worksheets[0].Cells;
                    Console.WriteLine("Verifying saved data:");
                    for (int row = 0; row <= cells.MaxDataRow; row++)
                    {
                        for (int col = 0; col <= cells.MaxDataColumn; col++)
                        {
                            Console.Write($"{cells[row, col].StringValue}\t");
                        }
                        Console.WriteLine();
                    }
                }
                else
                {
                    Console.Error.WriteLine($"Verification skipped: file '{outputPath}' not found.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Error during verification load:");
                Console.Error.WriteLine(ex);
            }
        }
    }
}
