// Title: How to position data labels at the inside end of columns in an Aspose.Cells column chart using C#
// Common Searches: Aspose.Cells C# set column chart data label position to InsideEnd | How to avoid label overlap in Aspose.Cells column charts using C# | Display values inside bars of an Excel column chart with Aspose.Cells | Customize data label font and color in Aspose.Cells column chart C# | Add a wrapped title to an Aspose.Cells chart in C#
// Tags: Aspose.Cells column chart label InsideEnd positioning | C# prevent overlapping data labels Aspose.Cells | Excel column chart data label font color Aspose.Cells | Aspose.Cells chart title text wrap C# | ShowValue true data labels Aspose.Cells column chart

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

// The example creates a workbook, adds a column chart with sample data, and configures the first series' data labels to show values positioned at the InsideEnd of each column while avoiding overlap, sets font size and color, enables automatic text, adds a wrapped title, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the column chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["A4"].PutValue("C");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Access the DataLabels of the first series
            DataLabels dataLabels = chart.NSeries[0].DataLabels;

            // Show the value inside each bar and position it at the inside end
            dataLabels.ShowValue = true;
            dataLabels.Position = LabelPositionType.InsideEnd; // Inside end of each column
            dataLabels.IsNeverOverlap = true;                  // Prevent overlapping
            dataLabels.IsAutoText = true;                      // Use automatic text
            dataLabels.Font.Size = 10;
            dataLabels.Font.Color = Color.Black;

            // Optional: add a title with text wrapping
            chart.Title.Text = "Column Chart – Data Labels Inside End";
            chart.Title.IsTextWrapped = true;

            // Save the workbook
            string outputPath = "ColumnChartInsideEndLabels.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
