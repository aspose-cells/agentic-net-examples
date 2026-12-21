// Title: How to set a 2‑point dark gray border on a chart area and plot area using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart area border thickness to 2 points | change chart border color to dark gray in Aspose.Cells .NET | apply wide line weight to column chart border using Aspose.Cells | set plot area border style with WeightType.WideLine in C# | Aspose.Cells example for chart border formatting
// Tags: chart area border weight Aspose.Cells | chart border color dark gray C# | plot area border weight Aspose.Cells | WeightType.WideLine chart formatting | column chart border styling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartBorderDemo
{
    // The example creates a workbook, adds a column chart with sample data, and formats both the chart area and plot area borders to a 2‑point (WeightType.WideLine) dark gray line before saving the file as ChartBorderDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["B4"].PutValue(25);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including headers)
                chart.SetChartDataRange("A1:B4", true);

                // Set chart border thickness (2 points) and color (dark gray)
                // WeightType.WideLine corresponds to a 2‑point line
                chart.ChartArea.Border.Weight = WeightType.WideLine;
                chart.ChartArea.Border.Color = Color.DarkGray;

                // Optionally set the PlotArea border for visual consistency
                chart.PlotArea.Border.Weight = WeightType.WideLine;
                chart.PlotArea.Border.Color = Color.DarkGray;

                // Save the workbook to a file
                string outputPath = "ChartBorderDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved to '{outputPath}'. Chart border set to 2 pt dark gray.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
