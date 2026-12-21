// Title: C# example: Export the first chart’s series data from an Excel workbook to a formatted JSON file with Aspose.Cells
// Common Searches: how to export chart series data to JSON using Aspose.Cells in C# | C# code to read chart NSeries values from an Excel file and save as JSON | extract chart series source range with Aspose.Cells and serialize to JSON | write Excel chart series to a JSON file using System.Text.Json in C# | Aspose.Cells example for converting chart data to JSON format
// Tags: Aspose.Cells export chart series to JSON | C# iterate chart NSeries range | extract chart series values using Aspose.Range | serialize Excel chart data with System.Text.Json | write chart series JSON file in C# | read chart data source range Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using Aspose.Cells;
using Aspose.Cells.Charts;

// Alias to avoid ambiguity with System.Range
using AsposeRange = Aspose.Cells.Range;

namespace ChartSeriesToJson
{
    // The sample loads an Excel workbook with Aspose.Cells, accesses the first worksheet's first chart, iterates each NSeries to obtain its source cell range, collects the cell values, builds a list of objects containing the series name and values, serializes the list to an indented JSON string using System.Text.Json, and writes the output to a JSON file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "chart_series.json";

            // Verify input file existence
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("Error: No charts found in the first worksheet.");
                    return;
                }

                Chart chart = worksheet.Charts[0];
                var seriesList = new List<object>();

                // Iterate through each series in the chart
                for (int i = 0; i < chart.NSeries.Count; i++)
                {
                    var nSeries = chart.NSeries[i];
                    string seriesName = nSeries.Name ?? string.Empty;
                    string valuesRange = nSeries.Values;

                    if (string.IsNullOrEmpty(valuesRange))
                    {
                        Console.WriteLine($"Warning: Series \"{seriesName}\" has no data range. Skipping.");
                        continue;
                    }

                    // Extract the address part after the sheet name (if present)
                    string address = valuesRange.Contains("!") ? valuesRange.Split('!')[1] : valuesRange;

                    // Create a range object for the series values
                    AsposeRange range;
                    try
                    {
                        range = worksheet.Cells.CreateRange(address);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Unable to parse range \"{valuesRange}\" for series \"{seriesName}\": {ex.Message}");
                        continue;
                    }

                    var values = new List<object>();
                    for (int row = range.FirstRow; row <= range.FirstRow + range.RowCount - 1; row++)
                    {
                        for (int col = range.FirstColumn; col <= range.FirstColumn + range.ColumnCount - 1; col++)
                        {
                            object cellValue = worksheet.Cells[row, col].Value;
                            values.Add(cellValue);
                        }
                    }

                    seriesList.Add(new
                    {
                        Name = seriesName,
                        Values = values
                    });
                }

                // Serialize series data to JSON
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Converters = { new JsonStringEnumConverter() }
                };
                string jsonOutput = JsonSerializer.Serialize(seriesList, jsonOptions);

                // Write JSON to file
                File.WriteAllText(outputFile, jsonOutput);
                Console.WriteLine($"Chart series exported successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
