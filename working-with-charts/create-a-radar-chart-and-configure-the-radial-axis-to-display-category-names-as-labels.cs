using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RadarChartExample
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

                // ------------------------------------------------------------
                // Populate sample data:
                // Column A – Category names (will be used as radial axis labels)
                // Column B – Values for the series
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("North");
                sheet.Cells["A3"].PutValue("South");
                sheet.Cells["A4"].PutValue("East");
                sheet.Cells["A5"].PutValue("West");

                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(40);
                sheet.Cells["B5"].PutValue(25);

                // ------------------------------------------------------------
                // Add a Radar chart
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Radar, 7, 0, 25, 12);
                Chart radarChart = sheet.Charts[chartIndex];

                // Set the data range for the series (values) and categories
                radarChart.NSeries.Add("B2:B5", true);          // Values
                radarChart.NSeries.CategoryData = "A2:A5";     // Category names

                // Optional: give the chart a title
                radarChart.Title.Text = "Sample Radar Chart";

                // ------------------------------------------------------------
                // Configure the radial (category) axis to show the category names
                // ------------------------------------------------------------
                // For a Radar chart the CategoryAxis is the axis that radiates from the centre.
                Axis radialAxis = radarChart.CategoryAxis;

                // Set a readable font size and make the labels bold
                radialAxis.TickLabels.Font.Size = 12;
                radialAxis.TickLabels.Font.IsBold = true;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "RadarChart.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Radar chart created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the radar chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}