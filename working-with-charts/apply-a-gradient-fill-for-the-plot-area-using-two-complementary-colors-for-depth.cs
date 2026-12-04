// Title: How to apply a vertical two‑color gradient fill to a chart plot area using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set vertical two‑color gradient on Excel chart plot area | Apply complementary color gradient to a chart plot area with Aspose.Cells .NET | Aspose.Cells FillFormat SetTwoColorGradient example for column chart | How to style Excel chart plot area with blue to orange gradient using Aspose.Cells | Create gradient background for chart plot area in a C# workbook
// Tags: two‑color gradient fill Aspose.Cells chart | vertical gradient direction plot area .NET | FillFormat.SetTwoColorGradient C# example | chart plot area background gradient Aspose.Cells | apply complementary colors to Excel chart area

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace GradientPlotAreaDemo
{
    // The sample creates a new workbook, adds a column chart with quarterly sales data, and uses Aspose.Cells' FillFormat.SetTwoColorGradient method to apply a vertical two‑color gradient (blue to orange) to the chart's plot area before saving the file as GradientPlotArea.xlsx.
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
                // Category labels
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Series 1 values
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // OPTIONAL: Give the chart a title
                chart.Title.Text = "Quarterly Sales";

                // Apply a two‑color gradient fill to the plot area
                // Choose complementary colors, e.g., Blue and Orange
                PlotArea plotArea = chart.PlotArea;
                Area plotAreaArea = plotArea.Area;
                FillFormat fill = plotAreaArea.FillFormat;

                // Set the gradient. Variant 1 corresponds to the first preset gradient direction.
                fill.SetTwoColorGradient(
                    Color.Blue,          // First color
                    Color.Orange,        // Second (complementary) color
                    GradientStyleType.Vertical, // Gradient direction
                    1);                  // Variant

                // Ensure the fill type is set to Gradient (SetTwoColorGradient does this internally,
                // but setting explicitly makes the intention clear)
                fill.FillType = FillType.Gradient;

                // Save the workbook
                string outputPath = "GradientPlotArea.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The chart's plot area now has a vertical two‑color gradient fill (Blue → Orange).");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while creating the gradient plot area:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
