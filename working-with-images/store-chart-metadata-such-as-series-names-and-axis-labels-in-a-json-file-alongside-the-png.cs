using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartExportWithMetadata
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputExcelPath = "input.xlsx";
            string outputPngPath = "chart.png";
            string outputJsonPath = "chart.json";

            // Validate input file
            if (!File.Exists(inputExcelPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputExcelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Use the first worksheet (or change the index as required)
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart
                if (sheet.Charts.Count == 0)
                {
                    Console.Error.WriteLine("Error: No charts found in the first worksheet.");
                    return;
                }

                // Get the first chart
                Chart chart = sheet.Charts[0];

                // -------------------------
                // 1. Extract chart metadata
                // -------------------------

                // Series names
                List<string> seriesNames = new List<string>();
                foreach (Series series in chart.NSeries)
                {
                    // The Name property may be empty if not explicitly set; fallback to the series values range
                    string name = series.Name;
                    if (string.IsNullOrEmpty(name))
                    {
                        name = series.Values ?? string.Empty;
                    }
                    seriesNames.Add(name);
                }

                // Axis titles (if they exist)
                string valueAxisTitle = chart.ValueAxis?.Title?.Text ?? string.Empty;
                string categoryAxisTitle = chart.CategoryAxis?.Title?.Text ?? string.Empty;

                // Build a metadata object
                var metadata = new
                {
                    ChartName = chart.Name,
                    SeriesNames = seriesNames,
                    ValueAxisTitle = valueAxisTitle,
                    CategoryAxisTitle = categoryAxisTitle,
                    // Optional: include the range of data used by the first series
                    SeriesDataRange = chart.NSeries.Count > 0 ? chart.NSeries[0].Values ?? string.Empty : string.Empty,
                    CategoryDataRange = chart.NSeries.CategoryData ?? string.Empty
                };

                // Serialize to JSON (indented for readability)
                string jsonString = JsonSerializer.Serialize(metadata, new JsonSerializerOptions { WriteIndented = true });

                // Write JSON file
                File.WriteAllText(outputJsonPath, jsonString);
                Console.WriteLine($"Chart metadata written to \"{outputJsonPath}\".");

                // ---------------------------------
                // 2. Render the chart to a PNG file
                // ---------------------------------

                // Rendering options – PNG format (default when using .png extension)
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions();

                // SheetRender renders the whole worksheet; the chart will appear on the page where it is placed.
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);

                // Render the first page (index 0). Adjust if the chart spans multiple pages.
                sheetRender.ToImage(0, outputPngPath);
                Console.WriteLine($"Chart image written to \"{outputPngPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}