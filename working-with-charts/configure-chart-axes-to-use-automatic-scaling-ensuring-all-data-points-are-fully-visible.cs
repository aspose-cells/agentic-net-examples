// Title: Configure chart axes to use automatic scaling in Aspose.Cells for .NET so every data point is displayed
// Common Searches: Aspose.Cells C# set chart value axis automatic minimum and maximum | How to enable auto scaling for X and Y axes in an Aspose.Cells column chart | C# Aspose.Cells automatic major and minor units for chart axes | Make all data points visible by using automatic axis scaling in Aspose.Cells | Aspose.Cells .NET chart axis visibility and auto scaling example
// Tags: chart axes auto scaling Aspose.Cells | value axis auto min max Aspose.Cells | category axis auto major unit Aspose.Cells | column chart auto scaling .NET | chart data visibility Aspose.Cells | chart axis visibility Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartAutomaticScalingDemo
{
    // The sample creates a workbook, adds month labels and sales values, inserts a column chart, and configures both the value (Y) and category (X) axes to use automatic minimum, maximum, major unit, and minor unit settings while keeping the axes visible, ensuring all data points are fully displayed in the saved XLSX file.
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
                // Categories (X‑axis)
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["A6"].PutValue("May");

                // Values (Y‑axis) – deliberately include a wide range to test scaling
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(450);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(800);
                sheet.Cells["B6"].PutValue(210);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B6", true);          // Values
                chart.NSeries.CategoryData = "A2:A6";     // Categories

                // Configure the value (Y) axis for automatic scaling
                Axis valueAxis = chart.ValueAxis;
                valueAxis.IsAutomaticMinValue = true;
                valueAxis.IsAutomaticMaxValue = true;
                valueAxis.IsAutomaticMajorUnit = true;
                valueAxis.IsAutomaticMinorUnit = true;
                // Ensure the axis is visible
                valueAxis.IsVisible = true;

                // Configure the category (X) axis for automatic scaling as well
                Axis categoryAxis = chart.CategoryAxis;
                categoryAxis.IsAutomaticMajorUnit = true;
                categoryAxis.IsAutomaticMinorUnit = true;
                categoryAxis.IsVisible = true;

                // Optional: give the chart a title
                chart.Title.Text = "Monthly Sales";
                chart.Title.IsVisible = true;

                // Save the workbook
                string outputPath = "ChartAutomaticScaling.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The chart axes are set to automatic scaling, ensuring all data points are fully visible.");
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
