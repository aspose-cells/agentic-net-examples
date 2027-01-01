using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace BatchChartInsertion
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // You can pass custom paths as command‑line arguments:
            //   dotnet run input.xlsx output.xlsx
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate over every worksheet in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        Cells cells = sheet.Cells;

                        // Determine the used data range.
                        int firstDataRow = cells.MinRow;          // zero‑based
                        int firstDataColumn = cells.MinColumn;    // zero‑based
                        int lastDataRow = cells.MaxDataRow;       // zero‑based
                        int lastDataColumn = cells.MaxDataColumn; // zero‑based

                        // Ensure there is at least one row of data beyond the header.
                        if (lastDataRow <= firstDataRow || lastDataColumn < firstDataColumn)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" does not contain enough data – skipping.");
                            continue;
                        }

                        // Convert to 1‑based indices for address strings.
                        string firstDataRow1 = (firstDataRow + 1).ToString();
                        string lastDataRow1 = (lastDataRow + 1).ToString();

                        // Assume column A holds categories, column B holds numeric values.
                        string categoryRange = $"A{firstDataRow1}:A{lastDataRow1}";
                        string valueRange = $"B{firstDataRow1}:B{lastDataRow1}";
                        // Combined range (categories + values) for a single series.
                        string combinedRange = $"A{firstDataRow1}:B{lastDataRow1}";

                        // Add a chart to the worksheet (position D2:L20).
                        int chartFromRow = 1;   // D2 => row index 1 (zero‑based)
                        int chartFromCol = 3;   // column D => index 3
                        int chartToRow   = 19;  // L20 => row index 19
                        int chartToCol   = 11;  // column L => index 11

                        // Add the chart and retrieve the Chart object.
                        int chartIdx = sheet.Charts.Add(ChartType.Column, chartFromRow, chartFromCol, chartToRow, chartToCol);
                        Chart chart = sheet.Charts[chartIdx];

                        // Set chart title.
                        chart.Title.Text = $"Sales Chart – {sheet.Name}";
                        chart.Title.Font.Size = 12;
                        chart.Title.Font.IsBold = true;

                        // Add series using the combined range (first column = categories, second column = values).
                        int seriesIndex = chart.NSeries.Add(combinedRange, true);
                        chart.NSeries[seriesIndex].Name = $"Series_{sheet.Name}";

                        // Optional styling.
                        chart.Legend.Position = LegendPositionType.Bottom;

                        Console.WriteLine($"Inserted chart into worksheet \"{sheet.Name}\" using range {combinedRange}.");
                    }
                    catch (Exception sheetEx)
                    {
                        Console.Error.WriteLine($"Error processing worksheet \"{sheet.Name}\": {sheetEx.Message}");
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}