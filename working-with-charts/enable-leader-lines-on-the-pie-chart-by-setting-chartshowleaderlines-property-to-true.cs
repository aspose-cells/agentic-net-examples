// Title: Enable and style leader lines on a pie chart with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable leader lines on pie chart series | set leader line style for pie chart using Aspose.Cells .NET | show data labels outside slices with leader lines in Aspose.Cells | customize pie chart leader line color and weight Aspose.Cells | save pie chart workbook with leader lines as XLSX using Aspose.Cells
// Tags: pie chart leader lines Aspose.Cells .NET | Series.HasLeaderLines property C# | leader line styling Aspose.Cells chart | outside data labels pie chart Aspose.Cells | save workbook as XLSX Aspose.Cells | chart series appearance customization Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing; // For LineType enum
using System.Drawing;

// The example creates a workbook, adds sample data, inserts a pie chart, enables leader lines for the series, customizes the leader line style (solid, 1 pt, dark gray), shows values and percentages with labels positioned outside each slice, and saves the result as an XLSX file using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the pie chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["B2"].PutValue(30);
            sheet.Cells["B3"].PutValue(45);
            sheet.Cells["B4"].PutValue(25);

            // Add a pie chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Pie, 6, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Enable leader lines for the first (and only) series
            Series series = chart.NSeries[0];
            series.HasLeaderLines = true;

            // Optional: customize the appearance of the leader lines
            series.LeaderLines.IsAuto = false;
            series.LeaderLines.Style = LineType.Solid;
            series.LeaderLines.WeightPt = 1.0;
            series.LeaderLines.Color = Color.DarkGray;

            // Show data labels outside the pie slices
            series.DataLabels.ShowValue = true;
            series.DataLabels.ShowPercentage = true;
            series.DataLabels.Position = LabelPositionType.OutsideEnd;

            // Save the workbook
            string outputPath = "LeaderLinesPieChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
