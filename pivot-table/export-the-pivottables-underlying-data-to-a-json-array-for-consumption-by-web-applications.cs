using System;
using System.Data;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Pivot;

class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook and add sample data
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data (same as Aspose.Cells pivot example)
                string[,] data = new string[,]
                {
                    { "fruit", "year", "amount" },
                    { "grape", "2020", "50" },
                    { "blueberry", "2020", "60" },
                    { "kiwi", "2020", "70" },
                    { "cherry", "2020", "80" },
                    { "grape", "2021", "90" },
                    { "blueberry", "2021", "100" },
                    { "kiwi", "2021", "110" },
                    { "cherry", "2021", "120" }
                };

                // Populate the worksheet with the sample data
                for (int r = 0; r < data.GetLength(0); r++)
                {
                    for (int c = 0; c < data.GetLength(1); c++)
                    {
                        cells[r, c].PutValue(data[r, c]);
                    }
                }

                // Create a pivot table based on the sample data
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!A1:C9", "A12", "DemoPivot");
                PivotTable pivot = pivots[pivotIndex];
                pivot.AddFieldToArea(PivotFieldType.Row, "fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "year");
                pivot.AddFieldToArea(PivotFieldType.Data, "amount");
                pivot.RefreshData();
                pivot.CalculateData();

                // Export the underlying source data of the pivot table to JSON
                // The source range is the same range used when creating the pivot: A1:C9
                string sourceRange = "A1:C9";
                DataTable dt = ExportRangeToDataTable(sheet, sourceRange);
                string json = JsonSerializer.Serialize(dt, new JsonSerializerOptions { WriteIndented = true });

                // Write JSON to a file
                string outputPath = "PivotSourceData.json";
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Pivot source data exported to JSON file: {outputPath}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    /// <summary>
    /// Converts a worksheet range (e.g., "A1:C9") to a DataTable.
    /// The first row of the range is treated as column headers.
    /// </summary>
    /// <param name="sheet">Worksheet containing the range.</param>
    /// <param name="range">Range in A1 style notation.</param>
    /// <returns>DataTable representing the range.</returns>
    private static DataTable ExportRangeToDataTable(Worksheet sheet, string range)
    {
        // Split the range into start and end cells (e.g., "A1" and "C9")
        string[] parts = range.Split(':');
        if (parts.Length != 2)
            throw new ArgumentException("Invalid range format. Expected format like \"A1:C9\".");

        // Create a CellArea from the start and end cells
        CellArea area = CellArea.CreateCellArea(parts[0], parts[1]);
        Cells cells = sheet.Cells;

        DataTable table = new DataTable();

        // Assume first row contains headers
        int headerRow = area.StartRow;
        for (int col = area.StartColumn; col <= area.EndColumn; col++)
        {
            string columnName = cells[headerRow, col].StringValue;
            if (string.IsNullOrEmpty(columnName))
                columnName = $"Column{col - area.StartColumn + 1}";

            // Ensure unique column names
            string uniqueName = columnName;
            int duplicateCount = 1;
            while (table.Columns.Contains(uniqueName))
            {
                uniqueName = $"{columnName}_{duplicateCount}";
                duplicateCount++;
            }
            table.Columns.Add(uniqueName, typeof(string));
        }

        // Populate rows starting after the header row
        for (int row = area.StartRow + 1; row <= area.EndRow; row++)
        {
            DataRow dr = table.NewRow();
            int colIndex = 0;
            for (int col = area.StartColumn; col <= area.EndColumn; col++)
            {
                dr[colIndex] = cells[row, col].StringValue;
                colIndex++;
            }
            table.Rows.Add(dr);
        }

        return table;
    }
}