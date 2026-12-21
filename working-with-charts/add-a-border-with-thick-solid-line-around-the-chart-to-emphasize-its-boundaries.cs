// Title: Add a thick solid black border to a chart area using Aspose.Cells for .NET (C#)
// Common Searches: how to set a thick solid border on a chart area with Aspose.Cells C# | Aspose.Cells C# chart border weight and color example | apply solid line style to chart area border in Aspose.Cells .NET | increase chart border thickness using WeightType.WideLine in Aspose.Cells | customize chart area border color and dash style with Aspose.Cells C#
// Tags: Aspose.Cells chart area border styling | C# set chart border weight | WeightType.WideLine chart border | chart border color customization Aspose.Cells | solid dash style chart border .NET

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartBorderDemo
{
    // The example creates a workbook, adds sample data and a column chart, then uses the ChartArea.Border object to apply a wide (thick) solid black border by setting Weight, Color, and DashType properties before saving the file.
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
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 7);
                Chart chart = sheet.Charts[chartIndex];
                chart.SetChartDataRange("A1:B4", true);

                // ---- Add a thick solid border around the entire chart ----
                // The ChartArea object represents the outer area of the chart.
                // Its Border property (type Line) defines the line style.
                Line chartBorder = chart.ChartArea.Border;

                // Use a predefined weight type for a thick line
                chartBorder.Weight = WeightType.WideLine; // Thick line

                // Set the line color and dash style
                chartBorder.Color = Color.Black;
                chartBorder.DashType = MsoLineDashStyle.Solid;

                // Save the workbook
                string outputPath = "ChartBorderDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Chart now has a thick solid border.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
