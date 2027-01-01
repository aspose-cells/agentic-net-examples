// Title: C# Aspose.Cells example: Loop through all charts in an Excel workbook and toggle legend visibility based on chart type
// Common Searches: Aspose.Cells C# iterate over all charts in a workbook to set ShowLegend | How to conditionally display chart legends by chart type using Aspose.Cells .NET | C# code for hiding legends on line and scatter charts with Aspose.Cells | Set legend visibility for pie, bar, and column charts in Excel via Aspose.Cells | Loop through worksheets and modify chart legend settings programmatically in C#
// Tags: iterate workbook charts Aspose.Cells C# | set ShowLegend property chart Aspose.Cells | conditional legend visibility Excel chart Aspose.Cells | chart type based legend toggle Aspose.Cells | process all worksheets charts Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLegendVisibilityDemo
{
    // The sample loads an existing Excel file, walks through each worksheet and every chart it contains, determines if the legend should be shown based on the chart type (pie, pie3D, doughnut, bar, column), sets the chart's ShowLegend property accordingly, logs the changes, and saves the workbook to a new file.
    class Program
    {
        /// <param name="type">The chart type.</param>
        /// <returns>True if the legend should be visible; otherwise false.</returns>
        private static bool ShouldShowLegend(ChartType type)
        {
            switch (type)
            {
                case ChartType.Pie:
                case ChartType.Pie3D:
                case ChartType.Doughnut:
                case ChartType.DoughnutExploded:
                case ChartType.Bar:
                case ChartType.Column:
                    return true;
                default:
                    return false;
            }
        }

        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists before attempting to load it.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ChartCollection charts = sheet.Charts;

                    // Process each chart in the worksheet.
                    for (int i = 0; i < charts.Count; i++)
                    {
                        Chart chart = charts[i];

                        bool legendShouldBeVisible = ShouldShowLegend(chart.Type);

                        // Set legend visibility using the correct property.
                        chart.ShowLegend = legendShouldBeVisible;

                        Console.WriteLine(
                            $"Worksheet '{sheet.Name}', Chart #{i + 1} ({chart.Type}): Legend visibility set to {legendShouldBeVisible}");
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
