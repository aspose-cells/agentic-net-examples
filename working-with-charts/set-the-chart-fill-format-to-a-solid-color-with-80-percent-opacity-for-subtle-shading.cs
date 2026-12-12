// Title: Set a solid light‑blue fill with 80% opacity on a chart's plot area using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set chart plot area solid fill color with transparency | how to apply 80% opacity fill to an Excel chart using Aspose.Cells .NET | C# Aspose.Cells FillFormat solid fill for column chart background | set chart background color to light blue with 20% transparency in Aspose.Cells | Aspose.Cells chart area fill transparency example in .NET
// Tags: chart plot area fill Aspose.Cells | fillformat transparency property .NET | excel chart background color setting | solid fill with opacity C# | Aspose.Cells chart fill example

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartFillExample
{
    // Creates a workbook, adds sample data and a column chart, then uses the FillFormat API to apply a solid light‑blue fill with 80 % opacity (20 % transparency) to the chart's plot area, and saves the file as XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file
            const string outputPath = "ChartWithSolidFill.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["B3"].PutValue(55);
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B4"].PutValue(80);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // ----- Set chart fill format to a solid color with 80% opacity -----
                // Choose a subtle color (e.g., light blue)
                Color fillColor = Color.LightBlue;

                // Configure the fill format for the chart's plot area
                FillFormat fill = chart.PlotArea.Area.FillFormat;
                fill.FillType = FillType.Solid;                     // Solid fill
                fill.SolidFill.Color = fillColor;                  // Set the color
                // Transparency is the inverse of opacity.
                // Opacity 80% => Transparency 20% (0.2)
                fill.SolidFill.Transparency = 0.2;                 // 20% transparent (80% opaque)

                // Optional: give the chart a title to verify it appears
                chart.Title.Text = "Sample Column Chart";

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The chart's fill is a solid light‑blue color with 80% opacity.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
