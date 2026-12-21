// Title: Load an XLSB workbook, calculate all formulas, and export data to JSON using Aspose.Cells for .NET (C#)
// Common Searches: how to load an xlsb file with Aspose.Cells and calculate all formulas in C# | export worksheet data from an XLSB workbook to JSON using Aspose.Cells .NET | Aspose.Cells C# example for converting XLSB to JSON with formula evaluation | C# code to serialize non‑null cells of an XLSB workbook to JSON | using LoadOptions to open XLSB and write JSON output with Aspose.Cells
// Tags: load xlsb workbook with LoadOptions | calculate formulas Aspose.Cells | serialize worksheet to JSON C# | export non-null cell values Aspose.Cells | A1 address cell mapping JSON Aspose

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsXlsbToJson
{
    // The sample loads an XLSB workbook using Aspose.Cells with LoadOptions, triggers full formula calculation, iterates each worksheet to collect non‑null cells keyed by their A1 addresses, builds a JSON‑serializable structure containing sheet names and rows, and writes the indented JSON to a specified file while handling missing inputs and runtime errors.
    class Program
    {
        static int Main(string[] args)
        {
            // Determine input and output paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsb";
            string outputPath = args.Length > 1 ? args[1] : "output.json";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return 1;
            }

            try
            {
                // Load the XLSB workbook with explicit LoadOptions for XLSB format
                var loadOptions = new LoadOptions(LoadFormat.Xlsb);
                var workbook = new Workbook(inputPath, loadOptions);

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Build a serializable representation of the workbook
                var workbookDto = new List<object>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    var sheetDto = new Dictionary<string, object>
                    {
                        ["Name"] = sheet.Name
                    };

                    var rowsDto = new List<Dictionary<string, object>>();

                    // Determine the used range
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        var rowDto = new Dictionary<string, object>();
                        bool hasData = false;

                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];

                            // Include the cell if it contains a non‑null value
                            if (cell.Type != CellValueType.IsNull)
                            {
                                // Use A1 style address for the key
                                string address = cell.Name;
                                object value = cell.Value;

                                // Preserve the original type where possible
                                rowDto[address] = value;
                                hasData = true;
                            }
                        }

                        if (hasData)
                        {
                            rowsDto.Add(rowDto);
                        }
                    }

                    sheetDto["Rows"] = rowsDto;
                    workbookDto.Add(sheetDto);
                }

                // Serialize to JSON with indentation
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };

                string json = JsonSerializer.Serialize(workbookDto, jsonOptions);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write JSON to the output file
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Successfully converted \"{inputPath}\" to JSON and saved as \"{outputPath}\".");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
        }
    }
}
