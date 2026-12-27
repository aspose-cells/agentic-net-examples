using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AdjustBarChartYAxis
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data for the bar chart
                // Category labels in column A
                cells["A1"].PutValue("Category");
                cells["A2"].PutValue("Item 1");
                cells["A3"].PutValue("Item 2");
                cells["A4"].PutValue("Item 3");
                cells["A5"].PutValue("Item 4");

                // Corresponding values in column B (some values exceed 500 to demonstrate scaling)
                cells["B1"].PutValue("Value");
                cells["B2"].PutValue(250);
                cells["B3"].PutValue(750);
                cells["B4"].PutValue(1200);
                cells["B5"].PutValue(900);

                // Add a bar chart to the worksheet
                // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = worksheet.Charts.Add(ChartType.Bar, 7, 0, 25, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                // The first parameter is the range for the series values, the second indicates that the range is for values (true)
                chart.NSeries.Add("B2:B5", true);
                // Set the category (X‑axis) labels
                chart.NSeries.CategoryData = "A2:A5";

                // Adjust the Y‑axis (value axis) scale to display from 0 to 1000
                Axis valueAxis = chart.ValueAxis;

                // Disable automatic min/max so we can set explicit values
                valueAxis.IsAutomaticMinValue = false;
                valueAxis.IsAutomaticMaxValue = false;

                // Set the desired range
                valueAxis.MinValue = 0;
                valueAxis.MaxValue = 1000;

                // Optional: set major unit for better readability (e.g., every 200 units)
                valueAxis.MajorUnit = 200;

                // Save the workbook to a file
                string outputPath = "BarChartYAxisScale.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Bar chart created successfully. Y‑axis scaled to 0‑1000.");
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}