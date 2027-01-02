using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsJsonExport
{
    class Program
    {
        /// <summary>
        /// Represents a simple DTO for JSON serialization containing a cell address and its value.
        /// </summary>
        public class CellInfo
        {
            public string? Address { get; set; }
            public object? Value { get; set; }
        }

        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise fall back to defaults.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.json";

            // Validate that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // We'll collect cell information from **all** worksheets.
                List<CellInfo> allCells = new List<CellInfo>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    IEnumerator enumerator = cells.GetEnumerator();

                    while (enumerator.MoveNext())
                    {
                        // The enumerator returns objects of type Cell.
                        Cell? cell = enumerator.Current as Cell;
                        if (cell == null)
                            continue; // Defensive check; should never happen.

                        // Skip empty cells (no value and no formula) to keep the JSON concise.
                        bool isEmpty = cell.Value == null && string.IsNullOrEmpty(cell.Formula);
                        if (isEmpty)
                            continue;

                        object cellValue = cell.Value;

                        // Convert Excel serial dates to DateTime for readability.
                        if (cell.Type == CellValueType.IsDateTime && cell.Value is double d)
                        {
                            cellValue = DateTime.FromOADate(d);
                        }

                        allCells.Add(new CellInfo
                        {
                            Address = $"{sheet.Name}!{cell.Name}",
                            Value = cellValue
                        });
                    }
                }

                // Serialize the list to JSON with indentation for readability.
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };

                string json = JsonSerializer.Serialize(allCells, jsonOptions);

                // Write the JSON to the output file.
                File.WriteAllText(outputPath, json);

                Console.WriteLine($"Successfully exported {allCells.Count} cells to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception should be reported.
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}