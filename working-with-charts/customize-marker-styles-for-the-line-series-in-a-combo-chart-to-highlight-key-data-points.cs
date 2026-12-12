// Title: Customize marker styles for specific points in a line series of an Excel combo chart with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set different marker shapes for max and min points in a line series of a combo chart | How to change marker size and color for individual data points in an Excel line series using Aspose.Cells | C# Aspose.Cells highlight specific data points in a combo chart with custom markers | Create a column‑line combo chart and customize point markers in Aspose.Cells for .NET | Set custom marker style for a line series in an Excel chart with Aspose.Cells API
// Tags: custom marker style line series Aspose.Cells | combo chart point marker customization C# | highlight max min data points Excel chart Aspose | set ChartPoint marker properties Aspose.Cells | column line combo chart Aspose.Cells .NET

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ComboChartMarkerCustomization
{
    // Demonstrates creating a workbook with monthly sales and target data, adding a column‑line combo chart, applying a default circular marker to the line series, locating the maximum and minimum target values, and assigning a red square marker to the max point and a green triangle marker to the min point before saving as ComboChartWithCustomMarkers.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // Populate sample data for a combo chart
                // Column series (sales) and Line series (target)
                // -------------------------------------------------
                // Header
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["C1"].PutValue("Target");

                // Sample data (12 months)
                string[] months = new string[]
                {
                    "Jan","Feb","Mar","Apr","May","Jun",
                    "Jul","Aug","Sep","Oct","Nov","Dec"
                };
                double[] sales = new double[] { 120, 150, 180, 130, 170, 200, 190, 210, 160, 180, 175, 190 };
                double[] target = new double[] { 130, 140, 160, 140, 150, 180, 185, 200, 170, 175, 180, 195 };

                for (int i = 0; i < months.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                    sheet.Cells[row, 0].PutValue(months[i]);   // Column A: Month
                    sheet.Cells[row, 1].PutValue(sales[i]);    // Column B: Sales
                    sheet.Cells[row, 2].PutValue(target[i]);   // Column C: Target
                }

                // -------------------------------------------------
                // Add a combo chart (Column + Line)
                // -------------------------------------------------
                // Add a chart of type Column first; later we will change the second series to Line
                int chartIndex = sheet.Charts.Add(ChartType.Column, 15, 0, 35, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Monthly Sales vs Target";

                // Add the column series (Sales)
                int colSeriesIdx = chart.NSeries.Add("B2:B13", true);
                Series colSeries = chart.NSeries[colSeriesIdx];
                colSeries.Name = "Sales";

                // Add the line series (Target)
                int lineSeriesIdx = chart.NSeries.Add("C2:C13", true);
                Series lineSeries = chart.NSeries[lineSeriesIdx];
                lineSeries.Name = "Target";

                // Change the second series to a line chart
                lineSeries.Type = ChartType.Line; // Set series type to Line

                // -------------------------------------------------
                // Customize marker style for the line series (Target)
                // -------------------------------------------------
                // Default marker for all points
                Marker defaultMarker = lineSeries.Marker;
                defaultMarker.MarkerStyle = ChartMarkerType.Circle;
                defaultMarker.MarkerSize = 8;
                defaultMarker.ForegroundColor = Color.Blue;
                defaultMarker.BackgroundColor = Color.LightBlue;

                // Highlight key data points:
                // 1) Maximum target value (largest point)
                // 2) Minimum target value (smallest point)
                // We'll locate these points and give them distinct markers.

                // Find indices of max and min target values
                double maxTarget = double.MinValue;
                double minTarget = double.MaxValue;
                int maxIdx = -1;
                int minIdx = -1;
                for (int i = 0; i < target.Length; i++)
                {
                    if (target[i] > maxTarget)
                    {
                        maxTarget = target[i];
                        maxIdx = i;
                    }
                    if (target[i] < minTarget)
                    {
                        minTarget = target[i];
                        minIdx = i;
                    }
                }

                // Access the point collection of the line series
                ChartPointCollection points = lineSeries.Points;

                // Ensure the collection has the expected number of points
                if (points.Count != target.Length)
                {
                    Console.WriteLine("Warning: Point count mismatch. Expected {0}, found {1}.", target.Length, points.Count);
                }

                // Helper to set a custom marker on a specific point
                void SetCustomMarker(int pointIndex, ChartMarkerType style, int size, Color foreColor, Color backColor)
                {
                    if (pointIndex < 0 || pointIndex >= points.Count)
                        return;

                    ChartPoint pt = points[pointIndex];
                    pt.Marker.MarkerStyle = style;
                    pt.Marker.MarkerSize = size;
                    pt.Marker.ForegroundColor = foreColor;
                    pt.Marker.BackgroundColor = backColor;
                }

                // Highlight maximum target point with a red square
                SetCustomMarker(maxIdx, ChartMarkerType.Square, 12, Color.Red, Color.Yellow);

                // Highlight minimum target point with a green triangle
                SetCustomMarker(minIdx, ChartMarkerType.Triangle, 12, Color.Green, Color.LightGreen);

                // -------------------------------------------------
                // Additional chart formatting (optional)
                // -------------------------------------------------
                chart.ShowLegend = true;
                chart.Legend.Position = LegendPositionType.Bottom;
                chart.CategoryAxis.Title.Text = "Month";
                chart.ValueAxis.Title.Text = "Amount";

                // Save the workbook
                string outputPath = "ComboChartWithCustomMarkers.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine("Workbook saved successfully to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
