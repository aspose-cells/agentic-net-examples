using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace CsvImportExample
{
    // Custom implementation of ICellsDataTable to provide CSV data to Aspose.Cells
    public class CsvCellsDataTable : ICellsDataTable
    {
        private readonly List<string[]> _rows = new List<string[]>();
        private readonly int _columnCount;
        private readonly string[] _columnNames;
        private int _cursor = -1; // used by BeforeFirst/Next

        public CsvCellsDataTable(string csvFilePath)
        {
            if (!File.Exists(csvFilePath))
                throw new FileNotFoundException($"CSV file not found: {csvFilePath}");

            using (var reader = new StreamReader(csvFilePath))
            {
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    // Simple CSV parsing (handles quoted fields with commas)
                    var fields = ParseCsvLine(line);
                    _rows.Add(fields);
                }
            }

            // Determine the maximum column count across all rows
            int maxCols = 0;
            foreach (var row in _rows)
                if (row.Length > maxCols) maxCols = row.Length;
            _columnCount = maxCols;

            // Use the first row as column names if present; otherwise generate generic names
            if (_rows.Count > 0)
            {
                var firstRow = _rows[0];
                var names = new string[_columnCount];
                for (int i = 0; i < _columnCount; i++)
                    names[i] = i < firstRow.Length ? firstRow[i] : $"Column{i + 1}";
                _columnNames = names;
            }
            else
            {
                _columnNames = new string[_columnCount];
                for (int i = 0; i < _columnCount; i++)
                    _columnNames[i] = $"Column{i + 1}";
            }
        }

        // ICellsDataTable members
        public int RowCount => _rows.Count;

        public int ColumnCount => _columnCount;

        // Total rows (same as RowCount)
        public int Count => RowCount;

        // Column names required by the interface
        public string[] Columns => _columnNames;

        public void BeforeFirst()
        {
            _cursor = -1;
        }

        public bool Next()
        {
            _cursor++;
            return _cursor < RowCount;
        }

        public object GetData(int row, int column)
        {
            if (row < 0 || row >= RowCount)
                throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 0 || column >= ColumnCount)
                throw new ArgumentOutOfRangeException(nameof(column));

            var currentRow = _rows[row];
            return column < currentRow.Length ? (object)currentRow[column] : string.Empty;
        }

        // Indexer by row/column
        public object this[int row, int column] => GetData(row, column);

        // Indexer by row (returns the first column value of the row)
        public object this[int row] => GetData(row, 0);

        // Indexer by column name (returns the value from the first data row)
        public object this[string columnName]
        {
            get
            {
                int colIndex = Array.IndexOf(_columnNames, columnName);
                if (colIndex < 0)
                    throw new ArgumentException($"Column name '{columnName}' does not exist.", nameof(columnName));
                // Return value from the first data row (row index 1 if header is shown)
                int dataRow = IsFieldNameShown ? 1 : 0;
                if (dataRow >= RowCount) return string.Empty;
                return GetData(dataRow, colIndex);
            }
        }

        // Not required for import; no‑op implementation
        public void SetData(int row, int column, object value) { }

        // Helper to parse a CSV line respecting quoted fields.
        private static string[] ParseCsvLine(string line)
        {
            var fields = new List<string>();
            bool inQuotes = false;
            var field = new StringBuilder();

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];

                if (c == '\"')
                {
                    if (inQuotes && i + 1 < line.Length && line[i + 1] == '\"')
                    {
                        // Escaped quote inside quoted field
                        field.Append('\"');
                        i++; // Skip the next quote
                    }
                    else
                    {
                        inQuotes = !inQuotes;
                    }
                }
                else if (c == ',' && !inQuotes)
                {
                    fields.Add(field.ToString());
                    field.Clear();
                }
                else
                {
                    field.Append(c);
                }
            }

            fields.Add(field.ToString()); // Add the last field
            return fields.ToArray();
        }

        // Helper used by the column‑name indexer to know if the first row is a header
        private bool IsFieldNameShown => true; // Fixed for this example (header row present)
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the CSV file (adjust as needed)
            string csvPath = "data.csv";

            // Ensure a sample CSV exists for demonstration
            if (!File.Exists(csvPath))
            {
                File.WriteAllText(csvPath,
@"Name,Age,Country
John Doe,30,USA
Jane Smith,25,UK
Bob Johnson,40,Canada");
                Console.WriteLine($"Sample CSV created at '{Path.GetFullPath(csvPath)}'");
            }

            try
            {
                // Create the custom data table from the CSV file
                ICellsDataTable csvDataTable = new CsvCellsDataTable(csvPath);

                // Create a new workbook and get the first worksheet's cells collection
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];
                var cells = worksheet.Cells;

                // Set import options (treat the first row as column headers)
                var importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true
                };

                // Import the CSV data starting at cell A1 (row 0, column 0)
                int importedRows = cells.ImportData(csvDataTable, 0, 0, importOptions);
                Console.WriteLine($"Imported {importedRows} rows from CSV.");

                // Save the workbook
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during import: {ex.Message}");
            }
        }
    }
}