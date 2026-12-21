// Title: Move chart legend to the bottom and hide its border using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart legend position to bottom | remove legend border in Aspose.Cells chart with C# | how to customize chart legend layout in Aspose.Cells for .NET | C# Aspose.Cells example moving legend and disabling its border | Aspose.Cells column chart legend formatting options
// Tags: chart legend bottom placement Aspose.Cells | disable legend border Aspose.Cells | Aspose.Cells column chart legend styling | chart layout customization Aspose.Cells | set legend position Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// This example creates a workbook, adds a column chart, displays the legend, moves the legend to the bottom, hides the legend border, and saves the file as an XLSX using Aspose.Cells for .NET (C#).
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");

            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.SetChartDataRange("A1:B4", true);

            // Ensure the legend is displayed
            chart.ShowLegend = true;

            // Move the legend to the bottom of the chart
            chart.Legend.Position = LegendPositionType.Bottom;

            // Hide the legend border for a cleaner layout
            chart.Legend.Border.IsVisible = false;

            // Save the workbook
            string outputPath = "ChartLegendDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
