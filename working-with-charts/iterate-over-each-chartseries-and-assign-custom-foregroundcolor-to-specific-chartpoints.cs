// Title: How to set a custom foreground color for each ChartPoint in an Aspose.Cells column chart using C#
// Common Searches: C# Aspose.Cells set individual column chart point colors | change foreground color of chart points in Aspose.Cells programmatically | apply solid fill pattern to each chart point in a column chart with Aspose.Cells | iterate over chart series and customize point borders Aspose.Cells .NET | example of customizing chart point colors in Aspose.Cells workbook
// Tags: chart point fill format Aspose.Cells C# | set foreground color for chart points Aspose.Cells | column chart point color customization .NET | iterate chart series points Aspose.Cells | solid fill format for chart points Aspose.Cells | chart point border styling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartPointForegroundColorDemo
{
    // The example creates a workbook, adds sample data, inserts a column chart, and then loops through each series and its ChartPoints. For every point it sets a solid fill pattern and assigns a foreground color (cycling red, green, blue, orange) and applies a black single‑line border. The workbook is saved as an .xlsx file with the customized chart.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for categories and values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["A5"].PutValue("D");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(40);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 12);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Optional: give the series a name
                chart.NSeries[0].Name = "Sample Series";

                // Iterate over each series in the chart
                for (int s = 0; s < chart.NSeries.Count; s++)
                {
                    Series series = chart.NSeries[s];
                    ChartPointCollection points = series.Points;

                    // Iterate over each point in the series
                    for (int i = 0; i < points.Count; i++)
                    {
                        ChartPoint point = points[i];

                        // Choose a custom color based on the point index
                        Color customColor;
                        switch (i % 4)
                        {
                            case 0: customColor = Color.Red; break;
                            case 1: customColor = Color.Green; break;
                            case 2: customColor = Color.Blue; break;
                            default: customColor = Color.Orange; break;
                        }

                        // Apply the custom foreground color to the point
                        // Set fill pattern to solid so the foreground color is visible
                        point.Area.FillFormat.Pattern = FillPattern.Solid;
                        point.Area.FillFormat.PatternFill.ForegroundColor = customColor;

                        // Optionally, set a border to make the point stand out
                        point.Border.Color = Color.Black;
                        point.Border.Weight = WeightType.SingleLine; // correct enum type
                    }
                }

                // Save the workbook with the customized chart
                string outputPath = "ChartPointForegroundColorDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
