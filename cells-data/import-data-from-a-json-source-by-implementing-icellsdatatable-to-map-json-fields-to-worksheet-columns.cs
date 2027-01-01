using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace JsonImportWithCustomDataTable
{
    // Implements ICellsDataTable to map JSON data to worksheet columns.
    public class JsonCellsDataTable : ICellsDataTable
    {
        private readonly List<Dictionary<string, JsonElement>> _rows;
        private readonly List<string> _columns;
        private int _position = -1; // Current row position for enumeration.

        public JsonCellsDataTable(string json)
        {
            // Parse JSON array of objects.
            using JsonDocument doc = JsonDocument.Parse(json);
            if (doc.RootElement.ValueKind != JsonValueKind.Array)
                throw new ArgumentException("Root JSON element must be an array of objects.");

            _rows = new List<Dictionary<string, JsonElement>>();
            var columnSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (JsonElement element in doc.RootElement.EnumerateArray())
            {
                if (element.ValueKind != JsonValueKind.Object)
                    continue; // Skip non‑object entries.

                var dict = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
                foreach (JsonProperty prop in element.EnumerateObject())
                {
                    dict[prop.Name] = prop.Value;
                    columnSet.Add(prop.Name);
                }
                _rows.Add(dict);
            }

            // Preserve column order as they first appear.
            _columns = new List<string>(columnSet);
        }

        // ICellsDataTable members -------------------------------------------------

        // Total number of rows.
        public int Count => _rows.Count;

        // Column names required by ICellsDataTable.
        public string[] Columns => _columns.ToArray();

        // Resets enumeration to before the first row.
        public void BeforeFirst() => _position = -1;

        // Moves to the next row; returns false if no more rows.
        public bool Next()
        {
            if (_position + 1 < _rows.Count)
            {
                _position++;
                return true;
            }
            return false;
        }

        // Indexer for the current row by column index.
        public object this[int columnIndex] => GetValue(_position, columnIndex);

        // Indexer for the current row by column name.
        public object this[string columnName] => GetValue(_position, GetColumnIndex(columnName));

        // Retrieves the value at the specified row/column.
        private object GetValue(int rowIndex, int columnIndex)
        {
            if (rowIndex < 0 || rowIndex >= _rows.Count)
                throw new IndexOutOfRangeException($"Row index {rowIndex} is out of range.");
            if (columnIndex < 0 || columnIndex >= _columns.Count)
                throw new IndexOutOfRangeException($"Column index {columnIndex} is out of range.");

            var row = _rows[rowIndex];
            string colName = _columns[columnIndex];

            if (!row.TryGetValue(colName, out JsonElement element))
                return null; // Missing property → treat as null.

            // Convert JsonElement to a .NET primitive that Aspose.Cells can handle.
            return element.ValueKind switch
            {
                JsonValueKind.String => element.GetString(),
                JsonValueKind.Number => element.TryGetInt64(out long l) ? (object)l :
                                          element.TryGetDouble(out double d) ? (object)d :
                                          element.GetDecimal(),
                JsonValueKind.True => true,
                JsonValueKind.False => false,
                JsonValueKind.Null => null,
                _ => element.GetRawText() // Fallback for objects/arrays.
            };
        }

        // Helper to find column index by name (case‑insensitive).
        private int GetColumnIndex(string name)
        {
            for (int i = 0; i < _columns.Count; i++)
            {
                if (string.Equals(_columns[i], name, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            throw new IndexOutOfRangeException($"Column name '{name}' not found.");
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load JSON from a file (replace with your actual path)
                // -----------------------------------------------------------------
                string jsonPath = "data.json";
                if (!File.Exists(jsonPath))
                {
                    Console.WriteLine($"JSON file not found: {jsonPath}");
                    return;
                }

                string jsonContent = File.ReadAllText(jsonPath);

                // -----------------------------------------------------------------
                // 2. Create the custom ICellsDataTable implementation
                // -----------------------------------------------------------------
                JsonCellsDataTable jsonTable = new JsonCellsDataTable(jsonContent);

                // -----------------------------------------------------------------
                // 3. Prepare a workbook and worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 4. Define import options – show column headers in the worksheet
                // -----------------------------------------------------------------
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true // Write column names as the first row.
                };

                // -----------------------------------------------------------------
                // 5. Import the custom data table into the worksheet starting at A1
                // -----------------------------------------------------------------
                int rowsImported = cells.ImportData(jsonTable, 0, 0, importOptions);
                Console.WriteLine($"Successfully imported {rowsImported} rows (including header).");

                // -----------------------------------------------------------------
                // 6. Auto‑fit columns for better readability
                // -----------------------------------------------------------------
                sheet.AutoFitColumns();

                // -----------------------------------------------------------------
                // 7. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "JsonImported.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred during JSON import:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}