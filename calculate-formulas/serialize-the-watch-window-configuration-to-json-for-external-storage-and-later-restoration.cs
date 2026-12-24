using Aspose.Cells;
using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;

// Alias to avoid ambiguity with System.Range
using CellsRange = Aspose.Cells.Range;

class WatchWindowSerialization
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string jsonPath = "watchWindow.json";
            const string outputPath = "output.xlsx";

            // Ensure the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];

            // Prepare a list to hold cell information for JSON serialization
            List<WatchInfo> watchList = new List<WatchInfo>();

            // Get the used range (MaxDisplayRange returns a Range object)
            CellsRange maxRange = sheet.Cells.MaxDisplayRange;
            int startRow = maxRange.FirstRow;
            int startCol = maxRange.FirstColumn;
            int endRow = startRow + maxRange.RowCount - 1;
            int endCol = startCol + maxRange.ColumnCount - 1;

            // Iterate through used cells and capture address and current value
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    Cell cell = sheet.Cells[row, col];
                    if (cell.Value != null)
                    {
                        watchList.Add(new WatchInfo
                        {
                            CellName = cell.Name,
                            Value = cell.Value?.ToString()
                        });
                    }
                }
            }

            // Serialize the watch list to a formatted JSON string
            string json = JsonSerializer.Serialize(watchList, new JsonSerializerOptions { WriteIndented = true });

            // Write the JSON to an external file for later restoration
            File.WriteAllText(jsonPath, json);
            Console.WriteLine($"Watch data saved to \"{jsonPath}\".");

            // -------------------------------------------------
            // Restoration example (could be in a separate run)
            // -------------------------------------------------

            // Ensure the JSON file exists before attempting restoration
            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"JSON file \"{jsonPath}\" not found. Skipping restoration.");
                workbook.Save(outputPath);
                return;
            }

            // Read the JSON back from storage
            string loadedJson = File.ReadAllText(jsonPath);

            // Deserialize into the list of watch information
            List<WatchInfo>? restoredWatches = null;
            try
            {
                restoredWatches = JsonSerializer.Deserialize<List<WatchInfo>>(loadedJson);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Deserialization error: {ex.Message}");
            }

            if (restoredWatches == null)
            {
                Console.WriteLine("Failed to deserialize watch data.");
                workbook.Save(outputPath);
                return;
            }

            // Apply restored values to the corresponding cells
            foreach (WatchInfo wi in restoredWatches)
            {
                if (!string.IsNullOrEmpty(wi.CellName))
                {
                    try
                    {
                        Cell cell = sheet.Cells[wi.CellName];
                        // Attempt to set the value; if conversion fails, keep original
                        cell.PutValue(wi.Value);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Could not restore cell \"{wi.CellName}\": {ex.Message}");
                    }
                }
            }

            // Save the workbook with the restored data
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved with restored data to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Helper class representing a cell entry for JSON serialization
    class WatchInfo
    {
        public string? CellName { get; set; }
        public string? Value { get; set; }
    }
}