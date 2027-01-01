// Title: Place a chart legend at the bottom with custom dimensions in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# set chart legend to bottom | how to change legend width and height in an Aspose.Cells chart | move Excel chart legend below the plot area using Aspose.Cells .NET | customize legend placement for column charts in Aspose.Cells | C# Aspose.Cells example for bottom legend positioning
// Tags: chart legend position Aspose.Cells | custom legend dimensions C# | bottom legend placement column chart | Aspose.Cells chart formatting legend | Excel chart legend customization .NET | set legend size Aspose.Cells | position legend below chart area Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, adds sample data, inserts a column chart, and then accesses the chart's Legend object to set its Position to Bottom, disables automatic sizing, and defines a custom width of 400 points and height of 30 points before saving the file as ChartWithBottomLegend.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["A4"].PutValue("C");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            // Parameters: chart type, upper‑left row, upper‑left column, lower‑right row, lower‑right column
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Access the legend and place it at the bottom of the chart area
            Legend legend = chart.Legend;
            legend.Position = LegendPositionType.Bottom;   // Bottom position
            legend.IsAutomaticSize = false;                // Allow manual sizing
            legend.Width = 400;                            // Width of the legend (points)
            legend.Height = 30;                            // Height of the legend (points)

            // Note: The IsOverlay property is no longer available in recent Aspose.Cells versions,
            // so it has been removed to ensure compilation.

            // Save the workbook to a file
            string outputPath = "ChartWithBottomLegend.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
