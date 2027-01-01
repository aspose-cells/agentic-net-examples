using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace GradientChartAreaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file
            string outputPath = "GradientChartArea.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(55);
                sheet.Cells["B4"].PutValue(80);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Apply a two‑color gradient to the chart area background
                //    Using the PlotArea's Area FillFormat
                FillFormat chartAreaFill = chart.PlotArea.Area.FillFormat;
                chartAreaFill.SetTwoColorGradient(
                    Color.Teal,          // First gradient color
                    Color.Orange,        // Second gradient color
                    GradientStyleType.Horizontal, // Gradient direction
                    1);                  // Variant (1‑4)

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the gradient chart area:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}