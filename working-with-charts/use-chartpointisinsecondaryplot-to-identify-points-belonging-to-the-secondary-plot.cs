// Title: Detect and list secondary plot points in a Pie‑of‑Pie chart with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to list points that are in the secondary plot of a pie of pie chart | using ChartPoint.IsInSecondaryPlot to identify secondary slices in Aspose.Cells charts | retrieve cell addresses of secondary plot points in an Aspose.Cells pie chart | C# example for marking and detecting secondary plot points in Aspose.Cells pie of pie | calculate chart and enumerate secondary plot points with Aspose.Cells API
// Tags: ChartPoint.IsInSecondaryPlot detection | pie of pie secondary plot Aspose.Cells | enumerate chart points C# Aspose.Cells | chart point cell address extraction Aspose.Cells | Aspose.Cells secondary slice identification

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace ChartPointSecondaryPlotDemo
{
    // Creates a workbook with a pie‑of‑pie chart, marks selected data points as belonging to the secondary plot via IsInSecondaryPlot, calculates the chart, iterates through the series points to list those flagged as secondary along with their cell addresses and values, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for a pie of pie chart
                // Column A – first series values
                // Column B – second series values (used for secondary plot)
                sheet.Cells["A1"].PutValue(50);
                sheet.Cells["A2"].PutValue(100);
                sheet.Cells["A3"].PutValue(150);
                sheet.Cells["A4"].PutValue(200); // extra point for secondary plot
                sheet.Cells["B1"].PutValue(60);
                sheet.Cells["B2"].PutValue(32);
                sheet.Cells["B3"].PutValue(50);
                sheet.Cells["B4"].PutValue(70); // extra point for secondary plot

                // Add a pie chart that supports secondary plots (Pie of Pie)
                // Aspose.Cells uses ChartType.Pie for pie of pie charts
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 5, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart (both columns)
                chart.NSeries.Add("A1:B4", true);

                // Mark specific points to appear in the secondary plot.
                // Indexes are zero‑based.
                chart.NSeries[0].Points[2].IsInSecondaryPlot = true;
                chart.NSeries[0].Points[3].IsInSecondaryPlot = true;

                // Optional: customize appearance so we can see the difference
                chart.NSeries[0].Points[2].Explosion = 20; // explode secondary slice
                chart.NSeries[0].Points[3].Explosion = 20;

                // Calculate the chart layout so that properties like IsInSecondaryPlot are up‑to‑date
                chart.Calculate();

                // Identify and list points that belong to the secondary plot
                Console.WriteLine("Points belonging to the secondary plot:");
                for (int i = 0; i < chart.NSeries[0].Points.Count; i++)
                {
                    ChartPoint pt = chart.NSeries[0].Points[i];
                    if (pt.IsInSecondaryPlot)
                    {
                        // Retrieve the underlying cell address for the point's value
                        // For a simple range like "A1:B4", the first series uses column A values.
                        string cellAddress = $"A{i + 1}";
                        Console.WriteLine($"  Point Index: {i}, Cell: {cellAddress}, Value: {pt.YValue}");
                    }
                }

                // Save the workbook with the chart
                string outputPath = "PieChartWithSecondaryPlot.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
