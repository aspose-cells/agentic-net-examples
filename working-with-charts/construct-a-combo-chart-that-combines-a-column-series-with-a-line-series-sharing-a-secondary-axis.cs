// Title: How to build a combo chart with column and line series on a secondary axis using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create combo chart with column and line series on secondary axis | C# Aspose.Cells add line series to a column chart and plot on a secondary axis | How to set different chart types for individual series in an Aspose.Cells workbook | Aspose.Cells example for displaying sales and profit data in a combo chart | C# code to format the primary value axis title in an Aspose.Cells chart
// Tags: combo chart creation Aspose.Cells .NET | column series with line series secondary axis Aspose.Cells | change series type to line Aspose.Cells | chart marker customization Aspose.Cells | primary value axis title formatting Aspose.Cells | export workbook to Xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ComboChartExample
{
    // The sample creates a new workbook, writes month labels, sales figures, and profit figures to cells, adds a column chart, inserts a line series plotted on a secondary axis with custom circular markers, assigns the category axis range, formats the primary value axis title, and saves the file as ComboChart.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Categories
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["A6"].PutValue("May");

                // Column series data (e.g., Sales)
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(130);
                sheet.Cells["B6"].PutValue(170);

                // Line series data (e.g., Profit)
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(50);
                sheet.Cells["C5"].PutValue(35);
                sheet.Cells["C6"].PutValue(55);

                // Add a combo chart (initially a Column chart)
                // Parameters: ChartType, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales and Profit Overview";

                // Add the first series (Column) using range B2:B6
                int colSeriesIdx = chart.NSeries.Add("B2:B6", true);
                Series colSeries = chart.NSeries[colSeriesIdx];
                colSeries.Name = "Sales";

                // Add the second series (Line) using range C2:C6
                int lineSeriesIdx = chart.NSeries.Add("C2:C6", true);
                Series lineSeries = chart.NSeries[lineSeriesIdx];
                lineSeries.Name = "Profit";
                lineSeries.Type = ChartType.Line;               // Change series type to Line
                lineSeries.PlotOnSecondAxis = true;            // Plot on secondary axis
                lineSeries.Marker.MarkerStyle = ChartMarkerType.Circle;
                // Marker size property is not available in the current API version; omitted.
                lineSeries.Marker.ForegroundColor = System.Drawing.Color.Red;
                lineSeries.Marker.BackgroundColor = System.Drawing.Color.Yellow;

                // Set category (X) axis data for both series
                chart.NSeries.CategoryData = "A2:A6";

                // Optional: format primary axis (value axis on the left)
                Axis primaryValueAxis = chart.ValueAxis;
                primaryValueAxis.Title.Text = "Sales";
                primaryValueAxis.Title.Font.Size = 10;
                primaryValueAxis.Title.Font.IsBold = true;
                primaryValueAxis.Title.Font.Color = System.Drawing.Color.DarkBlue;

                // Save the workbook
                string outputPath = "ComboChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Combo chart created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the combo chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
