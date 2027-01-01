using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsJsonExport
{
    // Represents style information of a cell
    public class CellStyleInfo
    {
        public string FontName { get; set; } = string.Empty;
        public double FontSize { get; set; }
        public string FontColor { get; set; } = string.Empty;          // Hex RGB
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public string BackgroundColor { get; set; } = string.Empty;    // Hex RGB
        public string HorizontalAlignment { get; set; } = string.Empty;
        public string VerticalAlignment { get; set; } = string.Empty;
    }

    // Represents a cell with its value and style
    public class CellInfo
    {
        public int Row { get; set; }          // Zero‑based row index
        public int Column { get; set; }       // Zero‑based column index
        public object Value { get; set; } = string.Empty;     // Raw cell value
        public CellStyleInfo Style { get; set; } = new CellStyleInfo();
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file
            string excelPath = "input.xlsx";

            // Path where the JSON output will be saved
            string jsonPath = "output.json";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: The file \"{excelPath}\" was not found.");
                    return;
                }

                // Load the workbook (lifecycle: load)
                Workbook workbook = new Workbook(excelPath);

                // Get the first worksheet (you can change the index or name as needed)
                Worksheet sheet = workbook.Worksheets[0];

                // Prepare a list to hold serialized cell data
                List<CellInfo> cells = new List<CellInfo>();

                // Determine the used range of the worksheet
                int maxRow = sheet.Cells.MaxDataRow;
                int maxColumn = sheet.Cells.MaxDataColumn;

                // Iterate through each cell in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell cell = sheet.Cells[row, col];

                        // Skip empty cells if you don't want them in the JSON
                        if (cell.Value == null)
                            continue;

                        // Extract style information
                        Style style = cell.GetStyle();

                        CellStyleInfo styleInfo = new CellStyleInfo
                        {
                            FontName = style.Font.Name,
                            FontSize = style.Font.Size,
                            FontColor = ColorToHex(style.Font.Color),
                            Bold = style.Font.IsBold,
                            Italic = style.Font.IsItalic,
                            BackgroundColor = ColorToHex(style.ForegroundColor),
                            HorizontalAlignment = style.HorizontalAlignment.ToString(),
                            VerticalAlignment = style.VerticalAlignment.ToString()
                        };

                        // Build the cell info object
                        CellInfo cellInfo = new CellInfo
                        {
                            Row = row,
                            Column = col,
                            Value = cell.Value,
                            Style = styleInfo
                        };

                        cells.Add(cellInfo);
                    }
                }

                // Serialize the list to JSON with indentation for readability
                JsonSerializerOptions options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Converters = { new JsonStringEnumConverter() }
                };

                string json = JsonSerializer.Serialize(cells, options);

                // Write JSON to file (lifecycle: save)
                File.WriteAllText(jsonPath, json);

                Console.WriteLine($"Worksheet data exported to JSON file: {jsonPath}");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display a friendly message
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        // Helper method to convert System.Drawing.Color to hex string (e.g., "#FF112233")
        private static string ColorToHex(Color color)
        {
            // If the color is empty (no color), return null
            if (color.IsEmpty)
                return null;

            return $"#{color.A:X2}{color.R:X2}{color.G:X2}{color.B:X2}";
        }
    }
}