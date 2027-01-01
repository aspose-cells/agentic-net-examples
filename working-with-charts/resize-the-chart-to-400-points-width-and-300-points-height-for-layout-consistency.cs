// Title: Resize an Aspose.Cells chart to 400 × 300 points using C#
// Common Searches: Aspose.Cells C# set chart width to 400 points | how to change chart height to 300 points with Aspose.Cells | programmatically resize chart object dimensions in Aspose.Cells .NET | disable automatic plot area sizing for precise chart size Aspose.Cells | set chartobject size in points Aspose.Cells C# example
// Tags: chartobject width property Aspose.Cells | chartobject height property Aspose.Cells | disable plotarea autosize Aspose.Cells | chart resizing points Aspose.Cells C# | set chart dimensions programmatically Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds sample data, inserts a column chart, then sets the chart's ChartObject Width to 400 points and Height to 300 points, disables automatic plot area sizing, and saves the result as ResizedChart.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Populate some sample data for the chart
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["A2"].PutValue("A");
        sheet.Cells["A3"].PutValue("B");
        sheet.Cells["A4"].PutValue("C");

        sheet.Cells["B1"].PutValue("Value");
        sheet.Cells["B2"].PutValue(10);
        sheet.Cells["B3"].PutValue(20);
        sheet.Cells["B4"].PutValue(30);

        // Add a column chart to the worksheet
        // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
        int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
        Chart chart = sheet.Charts[chartIndex];

        // Set the data range for the chart
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Resize the chart to 400 points width and 300 points height
        // ChartObject is a Shape that represents the chart container.
        // Width and Height are measured in points.
        chart.ChartObject.Width = 400;   // 400 points
        chart.ChartObject.Height = 300;  // 300 points

        // Optional: turn off automatic sizing of the plot area to keep the dimensions exact
        chart.PlotArea.IsAutomaticSize = false;

        // Save the workbook
        string outputPath = "ResizedChart.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Chart resized to 400x300 points and saved to '{outputPath}'.");
    }
}
