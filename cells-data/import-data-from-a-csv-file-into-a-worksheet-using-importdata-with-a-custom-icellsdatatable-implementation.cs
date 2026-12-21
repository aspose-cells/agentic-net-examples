// Title: Import a CSV file into an Aspose.Cells worksheet using a custom ICellsDataTable implementation in C#
// Common Searches: C# Aspose.Cells ImportData using a custom ICellsDataTable to read CSV files | how to import a CSV file into an Excel worksheet with ImportTableOptions in Aspose.Cells | example of loading CSV rows into a workbook without using DataTable in C# | Aspose.Cells ImportData CSV custom data source implementation tutorial | using ImportData and ImportTableOptions to map CSV header as field names in Aspose.Cells
// Tags: Aspose.Cells CSV import via ICellsDataTable | ImportData method header row option in Aspose.Cells | C# custom CSV source for worksheet cells | numeric parsing of CSV strings in Aspose.Cells | populate Excel workbook from CSV without DataTable

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace CsvImportExample
{
    // Custom implementation of ICellsDataTable to read CSV data
    // The sample defines a CsvCellsDataTable class that implements ICellsDataTable to read a CSV file, map header names, and provide typed values. A Workbook is created, the custom table is passed to Cells.ImportData with ImportTableOptions set to show field names, and the data is written starting at cell A1. Finally, the workbook is saved as an XLSX file.
    public class CsvCellsDataTable : ICellsDataTable
    {
        private readonly List<string[]> _rows = new List<string[]>();
        private readonly Dictionary<string, int> _headerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private int _currentRow = -1;

        public CsvCellsDataTable(string csvFilePath)
        {
            if (string.IsNullOrEmpty(csvFilePath))
                throw new ArgumentException("CSV file path must be provided.", nameof(csvFilePath));

            if (!File.Exists(csvFilePath))
                throw new FileNotFoundException("CSV file not found.", csvFilePath);

            // Read all lines
            using (var reader = new StreamReader(csvFilePath))
            {
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    // Simple CSV split – does not handle quoted commas
                    var columns = line.Split(',');
                    _rows.Add(columns);
                }
            }

            // Build header map from the first row (if present)
            if (_rows.Count > 0)
            {
                var header = _rows[0];
                for (int i = 0; i < header.Length; i++)
                {
                    var name = header[i].Trim();
                    if (!string.IsNullOrEmpty(name) && !_headerMap.ContainsKey(name))
                        _headerMap[name] = i;
                }
            }
        }

        // Number of rows in the CSV (including header row)
        public int Count => _rows.Count;

        // Column names extracted from the header row
        public string[] Columns => _headerMap.Keys.ToArray();

        // Reset enumeration pointer
        public void BeforeFirst()
        {
            _currentRow = -1;
        }

        // Move to next row; returns false when no more rows
        public bool Next()
        {
            _currentRow++;
            return _currentRow < _rows.Count;
        }

        // Indexer by row/column (zero‑based)
        public object this[int row, int column] => GetValue(row, column);

        // Indexer by column name (uses current row)
        public object this[string columnName]
        {
            get
            {
                if (_headerMap.TryGetValue(columnName, out int colIdx))
                    return GetValue(_currentRow, colIdx);
                return null;
            }
        }

        // Indexer by row only – returns the whole row as an object array
        public object this[int row]
        {
            get
            {
                if (row < 0 || row >= Count)
                    throw new ArgumentOutOfRangeException(nameof(row));

                var raw = _rows[row];
                var result = new object[Columns.Length];
                for (int i = 0; i < result.Length; i++)
                {
                    if (i < raw.Length)
                        result[i] = ParseValue(raw[i]);
                    else
                        result[i] = null;
                }
                return result;
            }
        }

        // Return the value at the specified row/column (zero‑based)
        public object GetValue(int row, int column)
        {
            if (row < 0 || row >= Count)
                throw new ArgumentOutOfRangeException(nameof(row));

            if (column < 0 || column >= Columns.Length)
                throw new ArgumentOutOfRangeException(nameof(column));

            var currentRow = _rows[row];
            if (column >= currentRow.Length)
                return null; // Missing column in this row

            return ParseValue(currentRow[column]);
        }

        // Helper to convert string to int/double when possible
        private static object ParseValue(string text)
        {
            if (int.TryParse(text, out int intVal))
                return intVal;
            if (double.TryParse(text, out double doubleVal))
                return doubleVal;
            return text;
        }

        // Not used for import; throws to indicate unsupported operation
        public void SetValue(int row, int column, object value)
        {
            throw new NotSupportedException("SetValue is not supported in CsvCellsDataTable.");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare a sample CSV file (if it does not exist)
                string csvPath = "sample.csv";
                if (!File.Exists(csvPath))
                {
                    File.WriteAllLines(csvPath, new[]
                    {
                        "ID,Name,Quantity,Price",
                        "1,Apple,10,0.5",
                        "2,Banana,20,0.3",
                        "3,Cherry,15,1.2"
                    });
                    Console.WriteLine($"Created sample CSV at '{Path.GetFullPath(csvPath)}'.");
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Build the custom ICellsDataTable from the CSV file
                CsvCellsDataTable csvTable = new CsvCellsDataTable(csvPath);

                // Set import options (show header row as field names)
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true
                };

                // Import the CSV data starting at cell A1 (row 0, column 0)
                int rowsImported = cells.ImportData(csvTable, 0, 0, importOptions);
                Console.WriteLine($"Successfully imported {rowsImported} rows from CSV.");

                // Save the workbook
                string outputPath = "CsvImportedWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
