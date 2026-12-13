// Title: Remove a specific series from an Excel chart by index using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# remove chart series by index | How to delete the second series from a column chart with Aspose.Cells | C# example for NSeries.RemoveAt in Aspose.Cells | Programmatically hide a data series in an Excel chart using Aspose.Cells .NET
// Tags: Aspose.Cells chart series removal C# | NSeries.RemoveAt method Aspose.Cells | delete Excel chart series .NET | modify column chart data series Aspose.Cells | remove chart series by index Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RemoveChartSeriesDemo
{
    // The sample loads or creates an Excel workbook with a column chart, accesses the first chart, validates a zero‑based series index, removes the specified series using the NSeries.RemoveAt method, and saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Try to load an existing workbook; if it doesn't exist, create a sample workbook with a chart.
            if (System.IO.File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with sample data and a chart containing multiple series.
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data
                cells["A1"].PutValue("Category");
                cells["A2"].PutValue("Q1");
                cells["A3"].PutValue("Q2");
                cells["A4"].PutValue("Q3");
                cells["A5"].PutValue("Q4");

                cells["B1"].PutValue("Series1");
                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);
                cells["B5"].PutValue(40);

                cells["C1"].PutValue("Series2");
                cells["C2"].PutValue(15);
                cells["C3"].PutValue(25);
                cells["C4"].PutValue(35);
                cells["C5"].PutValue(45);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add two series to the chart
                chart.NSeries.Add("B2:B5", true); // Series1 values
                chart.NSeries.Add("C2:C5", true); // Series2 values
                chart.NSeries.CategoryData = "A2:A5";

                // Name the series for clarity
                chart.NSeries[0].Name = "Series 1";
                chart.NSeries[1].Name = "Series 2";

                // Save the sample workbook so the user can see the original chart if desired
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Access the first worksheet (or any specific worksheet as needed)
            Worksheet ws = workbook.Worksheets[0];

            // Ensure there is at least one chart
            if (ws.Charts.Count == 0)
            {
                Console.WriteLine("No charts found in the worksheet.");
                return;
            }

            // For this demo, work with the first chart
            Chart targetChart = ws.Charts[0];

            // Determine which series index to remove.
            // Index is zero‑based. Change this value to remove a different series.
            int seriesIndexToRemove = 1; // Removes the second series

            // Validate the index
            if (seriesIndexToRemove < 0 || seriesIndexToRemove >= targetChart.NSeries.Count)
            {
                Console.WriteLine($"Invalid series index {seriesIndexToRemove}. Chart contains {targetChart.NSeries.Count} series.");
                return;
            }

            // Remove the series
            try
            {
                targetChart.NSeries.RemoveAt(seriesIndexToRemove);
                Console.WriteLine($"Series at index {seriesIndexToRemove} removed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error removing series: {ex.Message}");
                return;
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
