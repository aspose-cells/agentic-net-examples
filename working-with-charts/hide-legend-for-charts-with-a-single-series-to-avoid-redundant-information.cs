// Title: Hide chart legend for single‑series Excel charts using Aspose.Cells for .NET
// Common Searches: Aspose.Cells hide legend when chart has only one series C# | remove legend from single series column chart in .NET Excel | conditionally disable chart legend based on series count using Aspose.Cells | how to turn off legend for Excel chart with one data series in C# | Aspose.Cells chart.ShowLegend false for single series example
// Tags: chart.ShowLegend property Aspose.Cells | single series chart legend suppression .NET | conditional legend visibility Excel chart C# | Aspose.Cells hide chart legend programmatically | Excel column chart legend removal using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideLegendSingleSeriesChart
{
    // The example loads or creates a workbook, adds a column chart with a single data series, then iterates through all worksheets and charts; for each chart whose NSeries count equals one it sets ShowLegend to false, effectively hiding the redundant legend, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to an existing workbook (optional). If not supplied, a new workbook will be created.
            string inputPath = args.Length > 0 ? args[0] : string.Empty;
            // Output file name
            string outputPath = "Result.xlsx";

            Workbook workbook;

            if (!string.IsNullOrEmpty(inputPath) && System.IO.File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with sample data and a chart
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // Add a chart with a single series
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Quarterly Sales";

                Console.WriteLine("Created a new workbook with sample data and a single‑series chart.");
            }

            // Process each worksheet
            foreach (Worksheet ws in workbook.Worksheets)
            {
                // Process each chart in the worksheet
                foreach (Chart chart in ws.Charts)
                {
                    // If the chart has exactly one series, hide its legend
                    if (chart.NSeries.Count == 1)
                    {
                        // Option 1: Turn off the whole legend
                        chart.ShowLegend = false;

                        // Option 2 (alternative): Delete the single legend entry
                        // if (chart.Legend != null && chart.Legend.LegendEntries.Count > 0)
                        // {
                        //     chart.Legend.LegendEntries[0].IsDeleted = true;
                        // }

                        Console.WriteLine($"Legend hidden for chart \"{chart.Name}\" on sheet \"{ws.Name}\" (single series).");
                    }
                }
            }

            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
