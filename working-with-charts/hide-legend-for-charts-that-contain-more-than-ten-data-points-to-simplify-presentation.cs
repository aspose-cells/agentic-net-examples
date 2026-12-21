// Title: Hide the legend of an Excel chart when it contains more than ten data points with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# hide chart legend if series has over 10 points | programmatically remove Excel chart legend based on data point count using .NET | C# iterate charts in workbook and hide legends for large data sets Aspose | how to conditionally hide legend in Excel charts with Aspose.Cells library | set legend position to not docked and size zero in Aspose.Cells chart
// Tags: chart legend visibility Aspose.Cells | hide legend based on data point count | Aspose.Cells chart series point counting | set legend position NotDocked C# | Excel chart manipulation Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideChartLegends
{
    // The example loads an existing workbook or creates a new one, adds a sample chart, then iterates through every worksheet and chart. It totals the number of data points across all series, and if the count exceeds ten, it hides the chart legend by moving it off‑dock and setting its width and height to zero, finally saving the modified Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputFile = "input.xlsx";
            string outputFile = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load the workbook if it exists; otherwise create a new one.
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                    // Optionally add a sample worksheet with a chart for demonstration.
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "SampleSheet";

                    // Add sample data.
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["A4"].PutValue("C");
                    sheet.Cells["B2"].PutValue(5);
                    sheet.Cells["B3"].PutValue(15);
                    sheet.Cells["B4"].PutValue(25);

                    // Add a chart.
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";
                }

                // Iterate through every worksheet in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through every chart on the current worksheet.
                    foreach (Chart chart in sheet.Charts)
                    {
                        int totalDataPoints = 0;

                        // Sum the number of points in all series of the chart.
                        foreach (Series series in chart.NSeries)
                        {
                            totalDataPoints += series.Points.Count;
                        }

                        // If the chart contains more than ten data points, hide its legend.
                        if (totalDataPoints > 10)
                        {
                            // Hide legend by moving it off‑dock and setting its size to zero.
                            chart.Legend.Position = LegendPositionType.NotDocked;
                            chart.Legend.IsAutomaticSize = false;
                            chart.Legend.Width = 0;
                            chart.Legend.Height = 0;

                            Console.WriteLine(
                                $"Legend hidden for chart on sheet \"{sheet.Name}\" (Data points: {totalDataPoints}).");
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputFile);
                Console.WriteLine($"Processing complete. Modified workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
