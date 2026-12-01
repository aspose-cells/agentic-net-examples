// Title: Export the underlying data of an Excel PivotTable to a JSON array using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export PivotTable DataBodyRange to JSON file | How to get underlying data from Excel PivotTable and save as JSON using .NET | Convert Excel PivotTable rows to JSON array with Aspose.Cells | C# read PivotTable data range and serialize to JSON using Aspose.Cells | Export PivotTable source data to JSON for web application in .NET
// Tags: Aspose.Cells PivotTable JSON export | C# Excel range to JSON serialization | Extract PivotTable underlying data .NET | DataBodyRange JSON conversion Aspose | Web-friendly JSON from Excel pivot

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableJsonExport
{
    // The example loads an Excel workbook, accesses the first worksheet's first PivotTable, reads its DataBodyRange, uses the first row as column headers, builds a list of dictionaries for each data row, serializes the list to an indented JSON array, and writes the output to "pivot_underlying_data.json" for easy consumption by web applications.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "pivot_underlying_data.json";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: File '{inputFile}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Assume the first worksheet contains the PivotTable.
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the collection of PivotTables on the worksheet.
                PivotTableCollection pivotTables = worksheet.PivotTables;

                if (pivotTables == null || pivotTables.Count == 0)
                {
                    Console.WriteLine("No PivotTables found in the worksheet.");
                    return;
                }

                // Use the first PivotTable for this example.
                PivotTable pivot = pivotTables[0];

                // Export the pivot's underlying data (DataBodyRange) to JSON.
                ExportRangeToJson(pivot.DataBodyRange, worksheet, outputFile);
                Console.WriteLine($"Underlying data exported successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
            }
        }

        // Parses a range string like "A1:C9" into a CellArea.
        private static CellArea? ParseCellArea(string range)
        {
            if (string.IsNullOrWhiteSpace(range))
                return null;

            string[] cells = range.Split(':');
            if (cells.Length == 2)
                return CellArea.CreateCellArea(cells[0], cells[1]);

            // Single‑cell range.
            return CellArea.CreateCellArea(range, range);
        }

        /// <param name="area">The cell area to export.</param>
        /// <param name="sheet">Worksheet that contains the area.</param>
        /// <param name="outputPath">File path where JSON will be written.</param>
        private static void ExportRangeToJson(CellArea area, Worksheet sheet, string outputPath)
        {
            try
            {
                Cells cells = sheet.Cells;

                // Read header names from the first row of the area.
                List<string> headers = new List<string>();
                for (int col = area.StartColumn; col <= area.EndColumn; col++)
                {
                    object headerValue = cells[area.StartRow, col].Value;
                    string header = headerValue?.ToString() ?? $"Column{col}";
                    headers.Add(header);
                }

                // Read data rows.
                List<Dictionary<string, object>> rows = new List<Dictionary<string, object>>();
                for (int row = area.StartRow + 1; row <= area.EndRow; row++)
                {
                    Dictionary<string, object> rowDict = new Dictionary<string, object>();
                    bool hasData = false;

                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                    {
                        object cellValue = cells[row, col].Value;
                        if (cellValue != null && !(cellValue is string s && string.IsNullOrWhiteSpace(s)))
                            hasData = true;

                        rowDict[headers[col - area.StartColumn]] = cellValue;
                    }

                    if (hasData)
                        rows.Add(rowDict);
                }

                // Serialize to JSON.
                var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(rows, jsonOptions);
                File.WriteAllText(outputPath, json);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error exporting range to JSON: {ex.Message}");
            }
        }
    }
}
