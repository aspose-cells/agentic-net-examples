using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace WorksheetBackup
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file
            string excelPath = @"C:\Data\SourceWorkbook.xlsx";

            // Path to the output JSON file
            string jsonPath = @"C:\Data\WorksheetBackup.json";

            // Load the workbook
            Workbook workbook = new Workbook(excelPath);

            // Choose the first worksheet (you can change the index or name as needed)
            Worksheet sheet = workbook.Worksheets[0];

            // Create a list to hold address‑value pairs
            var cellData = new List<CellAddressValue>();

            // Get the used range of the worksheet
            var cells = sheet.Cells;
            var maxRow = cells.MaxDataRow;
            var maxColumn = cells.MaxDataColumn;

            // Enumerate all cells within the used range
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell cell = cells[row, col];
                    // Skip empty cells
                    if (cell.Type == CellValueType.IsNull)
                        continue;

                    // Store the cell address (e.g., "A1") and its string representation
                    cellData.Add(new CellAddressValue
                    {
                        Address = cell.Name,
                        Value = cell.Value?.ToString()
                    });
                }
            }

            // Serialize the list to JSON with indentation for readability
            var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
            string json = JsonSerializer.Serialize(cellData, jsonOptions);

            // Write JSON to file
            File.WriteAllText(jsonPath, json);

            Console.WriteLine($"Worksheet data has been backed up to {jsonPath}");
        }
    }

    // Helper class representing a cell's address and its value
    public class CellAddressValue
    {
        public string Address { get; set; }
        public string Value { get; set; }
    }
}