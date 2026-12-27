using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace TrendlineDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for a line chart
                worksheet.Cells["A1"].PutValue("Month");
                worksheet.Cells["B1"].PutValue("Sales");

                worksheet.Cells["A2"].PutValue("Jan");
                worksheet.Cells["A3"].PutValue("Feb");
                worksheet.Cells["A4"].PutValue("Mar");
                worksheet.Cells["A5"].PutValue("Apr");
                worksheet.Cells["A6"].PutValue("May");

                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(150);
                worksheet.Cells["B4"].PutValue(170);
                worksheet.Cells["B5"].PutValue(160);
                worksheet.Cells["B6"].PutValue(190);

                // Add a line chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Line, 8, 0, 25, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the series (values) and categories
                chart.NSeries.Add("B2:B6", true);          // Values
                chart.NSeries.CategoryData = "A2:A6";      // Categories
                chart.NSeries[0].Name = "Monthly Sales";

                // Add a linear trendline to the first series
                int trendlineIndex = chart.NSeries[0].TrendLines.Add(TrendlineType.Linear);
                Trendline trendline = chart.NSeries[0].TrendLines[trendlineIndex];

                // Display equation and R‑squared value
                trendline.DisplayEquation = true;
                trendline.DisplayRSquared = true;

                // Customize appearance of the trendline
                trendline.Name = "Linear Trend";
                trendline.Color = Color.DarkBlue;
                trendline.DashType = MsoLineDashStyle.Solid;
                // Set line thickness using WeightType enum (WideLine for a thicker line)
                trendline.Weight = WeightType.WideLine;

                // Ensure data labels are turned on (required for equation/R² display)
                trendline.IsNameAuto = false; // keep custom name
                trendline.IsAuto = true;      // let Excel calculate automatically

                // Save the workbook
                string outputPath = "TrendlineWithEquation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}