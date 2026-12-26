using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace RadialGradientChartDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            const string outputPath = "RadialGradientChart.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["A4"].PutValue("Cherry");

            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["B2"].PutValue(30);
            sheet.Cells["B3"].PutValue(45);
            sheet.Cells["B4"].PutValue(25);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // ------------------------------
            // Apply a radial gradient fill
            // ------------------------------

            // Access the PlotArea's FillFormat
            Area plotArea = chart.PlotArea.Area;
            FillFormat fill = plotArea.FillFormat;

            // Define gradient colors
            Color colorCenter = Color.White;                     // Center color
            Color colorEdge   = Color.SteelBlue;                // Edge color

            // Apply a two‑color radial gradient (FromCenter) as Aspose.Cells does not expose a three‑color API
            fill.FillType = FillType.Gradient;
            fill.SetTwoColorGradient(colorCenter, colorEdge, GradientStyleType.FromCenter, 1);

            // Optional: hide the chart border for a cleaner look
            chart.PlotArea.Border.IsVisible = false;

            // Save the workbook
            try
            {
                // Ensure the directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}