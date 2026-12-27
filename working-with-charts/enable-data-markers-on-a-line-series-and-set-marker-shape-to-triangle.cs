using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsLineChartMarkerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the line chart
                // Column A – Category (X axis)
                // Column B – Values (Y axis)
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["A6"].PutValue("May");

                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(130);
                sheet.Cells["B6"].PutValue(170);

                // Add a line chart to the worksheet
                // Using ChartType.LineWithDataMarkers ensures markers are enabled by default,
                // but we will explicitly set the marker style to demonstrate the API.
                int chartIndex = sheet.Charts.Add(ChartType.Line, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series (Y values)
                chart.NSeries.Add("B2:B6", true);
                // Set the category (X) data for the series
                chart.NSeries.CategoryData = "A2:A6";

                // Access the first (and only) series
                Series series = chart.NSeries[0];

                // Enable markers and set the marker shape to Triangle
                series.Marker.MarkerStyle = ChartMarkerType.Triangle;
                series.Marker.MarkerSize = 9; // Larger size for better visibility

                // Optional: set marker colors
                series.Marker.ForegroundColor = Color.DarkBlue;   // Border color of the marker
                series.Marker.BackgroundColor = Color.LightBlue; // Fill color of the marker

                // Set chart title and axis titles for clarity
                chart.Title.Text = "Monthly Sales with Triangle Markers";
                chart.CategoryAxis.Title.Text = "Month";
                chart.ValueAxis.Title.Text = "Sales";

                // Save the workbook to a file
                string outputPath = "LineChartWithTriangleMarkers.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Chart created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}