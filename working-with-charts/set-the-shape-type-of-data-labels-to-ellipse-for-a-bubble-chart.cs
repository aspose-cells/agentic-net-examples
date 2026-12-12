// Title: How to set ellipse-shaped data labels for a bubble chart with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set bubble chart data label shape to ellipse | how to change data label shape to ellipse in an Aspose.Cells bubble chart | C# example for customizing bubble chart data labels using DataLabelShapeType.Ellipse | Aspose.Cells chart series DataLabels.ShapeType property usage in .NET | display X, Y and bubble size values with ellipse-shaped labels in Aspose.Cells
// Tags: ellipse data label shape Aspose.Cells | bubble chart label formatting Aspose.Cells C# | DataLabels.ShapeType property Aspose.Cells | customize chart series labels Aspose.Cells .NET | export workbook with ellipse labels Aspose.Cells | show value category bubble size labels Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The sample creates a workbook, fills columns with X, Y, and bubble size data, adds a bubble chart, configures the series with X values, Y values, and bubble sizes, enables data labels to show value, category name, and bubble size, sets the label shape to an ellipse via DataLabelShapeType.Ellipse, customizes font and position, and saves the file as BubbleChartWithEllipseDataLabels.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate data for a bubble chart
            // Columns: X values, Y values, Bubble sizes
            sheet.Cells["A1"].PutValue("X");
            sheet.Cells["B1"].PutValue("Y");
            sheet.Cells["C1"].PutValue("Size");

            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["A3"].PutValue(2);
            sheet.Cells["A4"].PutValue(3);
            sheet.Cells["A5"].PutValue(4);

            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);
            sheet.Cells["B5"].PutValue(40);

            sheet.Cells["C2"].PutValue(5);
            sheet.Cells["C3"].PutValue(10);
            sheet.Cells["C4"].PutValue(15);
            sheet.Cells["C5"].PutValue(20);

            // Add a bubble chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Bubble, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Add a series to the chart using Y values; X values are set separately
            int seriesIdx = chart.NSeries.Add("B2:B5", true);
            Series series = chart.NSeries[seriesIdx];

            // Set X values and bubble sizes for the series
            series.XValues = "A2:A5";
            series.BubbleSizes = "C2:C5";

            // Enable data labels and set their shape to ellipse
            series.DataLabels.ShowValue = true;          // Show the Y value
            series.DataLabels.ShowCategoryName = true;   // Show the X value (category)
            series.DataLabels.ShowBubbleSize = true;     // Show bubble size
            series.DataLabels.ShapeType = DataLabelShapeType.Ellipse;

            // Optional: customize appearance of the data labels
            series.DataLabels.Font.Color = System.Drawing.Color.DarkBlue;
            series.DataLabels.Font.IsBold = true;
            series.DataLabels.Position = LabelPositionType.Center;

            // Save the workbook
            string outputPath = "BubbleChartWithEllipseDataLabels.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
