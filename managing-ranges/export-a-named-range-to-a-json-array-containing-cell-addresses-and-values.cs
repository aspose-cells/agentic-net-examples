using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace ExportNamedRangeToJson
{
    class Program
    {
        /// <summary>
        /// Represents a single cell entry in the exported JSON.
        /// </summary>
        public class CellInfo
        {
            public string? Address { get; set; }
            public object? Value { get; set; }
        }

        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportNamedRangeToJson <workbookPath> <namedRange>");
                Console.WriteLine("Example: ExportNamedRangeToJson Sample.xlsx MyRange");
                return;
            }

            string workbookPath = args[0];
            string namedRangeName = args[1];

            // Ensure the workbook file exists before attempting to load it
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve the named range definition
                Name? name = workbook.Worksheets.Names[namedRangeName];
                if (name == null)
                {
                    Console.WriteLine($"Error: Named range '{namedRangeName}' does not exist in the workbook.");
                    return;
                }

                // Obtain the actual Range object that the name refers to
                AsposeRange range = name.GetRange();
                if (range == null)
                {
                    Console.WriteLine($"Error: Unable to resolve the range for named range '{namedRangeName}'.");
                    return;
                }

                // Get the worksheet that contains the range
                Worksheet worksheet = range.Worksheet;

                // Prepare a list to hold cell information
                List<CellInfo> cellsInfo = new List<CellInfo>();

                // Iterate through each cell in the range
                for (int row = 0; row < range.RowCount; row++)
                {
                    for (int col = 0; col < range.ColumnCount; col++)
                    {
                        int absoluteRow = range.FirstRow + row;
                        int absoluteColumn = range.FirstColumn + col;

                        Cell cell = worksheet.Cells[absoluteRow, absoluteColumn];

                        // Build the address in A1 style (e.g., "B2")
                        string address = cell.Name;

                        // Retrieve the cell's value; if the cell is empty, use null
                        object? value = cell.Value;

                        cellsInfo.Add(new CellInfo
                        {
                            Address = address,
                            Value = value
                        });
                    }
                }

                // Serialize the list to JSON (pretty printed)
                JsonSerializerOptions jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Converters = { new JsonStringEnumConverter() }
                };

                string jsonOutput = JsonSerializer.Serialize(cellsInfo, jsonOptions);

                // Determine output file name (same directory as input workbook)
                string outputFileName = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? string.Empty,
                    $"{Path.GetFileNameWithoutExtension(workbookPath)}_{namedRangeName}.json");

                File.WriteAllText(outputFileName, jsonOutput);

                Console.WriteLine($"Successfully exported named range '{namedRangeName}' to JSON file '{outputFileName}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}