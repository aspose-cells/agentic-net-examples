// Title: Set the plot area background of an Excel chart to light yellow using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart plot area fill color to light yellow | How to change the background color of a chart's plot area in a .xlsx file with Aspose.Cells | C# example for applying solid fill to Excel chart plot area using Aspose.Cells | Customize chart plot area background and border in Aspose.Cells workbook | Set gray border and light yellow fill for Excel chart plot area in C#
// Tags: Chart.PlotArea.FillFormat solid fill Aspose.Cells | Excel chart background color customization C# | Plot area border color Aspose.Cells | Aspose.Cells chart formatting example | pale yellow chart background Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartPlotAreaBackgroundDemo
{
    // Creates a new workbook, adds sample data, inserts a column chart, applies a solid LightYellow fill to the chart's plot area with a gray border, and saves the file as ChartPlotAreaBackgroundDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("Jan");
                worksheet.Cells["A3"].PutValue("Feb");
                worksheet.Cells["A4"].PutValue("Mar");
                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(150);
                worksheet.Cells["B4"].PutValue(180);

                // Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Set the plot area background color to Light Yellow
                chart.PlotArea.Area.FillFormat.FillType = FillType.Solid;
                chart.PlotArea.Area.FillFormat.SolidFill.Color = Color.LightYellow;

                // Optional: make the border of the plot area visible for demonstration
                chart.PlotArea.Border.Color = Color.Gray;
                chart.PlotArea.Border.Weight = WeightType.SingleLine; // Use enum instead of int

                // Save the workbook
                string outputPath = "ChartPlotAreaBackgroundDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The chart's plot area background color is set to Light Yellow.");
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
