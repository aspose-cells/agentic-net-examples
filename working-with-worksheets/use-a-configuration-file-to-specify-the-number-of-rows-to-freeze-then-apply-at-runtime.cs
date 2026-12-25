using System;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace FreezePanesDemo
{
    // Configuration model matching the JSON structure
    public class FreezeConfig
    {
        public int FreezeRows { get; set; } = 0;      // Number of rows to freeze (top pane)
        public int FreezeColumns { get; set; } = 0;   // Number of columns to freeze (left pane)
        public string InputFile { get; set; } = "input.xlsx";   // Path to source workbook
        public string OutputFile { get; set; } = "output_frozen.xlsx"; // Path to save result
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine configuration file location
                string configPath = "config.json";
                if (args.Length > 0)
                {
                    configPath = args[0];
                }

                if (!File.Exists(configPath))
                {
                    Console.Error.WriteLine($"Configuration file not found: {configPath}");
                    return;
                }

                // Read and deserialize configuration
                FreezeConfig config = JsonSerializer.Deserialize<FreezeConfig>(File.ReadAllText(configPath));
                if (config == null)
                {
                    Console.Error.WriteLine("Failed to parse configuration.");
                    return;
                }

                // Validate configuration values
                if (config.FreezeRows < 0 || config.FreezeColumns < 0)
                {
                    Console.Error.WriteLine("FreezeRows and FreezeColumns must be non‑negative integers.");
                    return;
                }

                if (!File.Exists(config.InputFile))
                {
                    Console.Error.WriteLine($"Input workbook not found: {config.InputFile}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(config.InputFile);
                Worksheet worksheet = workbook.Worksheets[0]; // operate on the first sheet

                // Determine the cell that marks the freeze point.
                // FreezeRows rows means the first (FreezeRows) rows stay visible; the freeze point is the row after them.
                // Same logic for columns.
                int freezeRowIndex = config.FreezeRows;      // zero‑based index of the row where the split occurs
                int freezeColumnIndex = config.FreezeColumns; // zero‑based index of the column where the split occurs

                // If both rows and columns are zero, nothing to freeze.
                if (freezeRowIndex == 0 && freezeColumnIndex == 0)
                {
                    Console.WriteLine("No rows or columns specified to freeze. Workbook will be saved unchanged.");
                }
                else
                {
                    // Use the overload that takes row, column, freezedRows, freezedColumns.
                    // The first two parameters specify the cell where the split occurs (zero‑based).
                    // The last two specify how many rows/columns are frozen in the top‑left pane.
                    worksheet.FreezePanes(freezeRowIndex, freezeColumnIndex, config.FreezeRows, config.FreezeColumns);
                    Console.WriteLine($"Applied FreezePanes: {config.FreezeRows} rows, {config.FreezeColumns} columns.");
                }

                // Save the modified workbook
                workbook.Save(config.OutputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {config.OutputFile}");
            }
            catch (Exception ex)
            {
                // Unhandled exceptions are reported with full details.
                Console.Error.WriteLine($"An error occurred: {ex.GetType().Name} - {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}