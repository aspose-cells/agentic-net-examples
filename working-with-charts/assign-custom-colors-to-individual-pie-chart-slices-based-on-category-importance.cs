// Title: How to color individual pie chart slices by importance level using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set slice color based on cell value | change pie chart slice fill color according to importance column in Excel with Aspose.Cells | apply conditional colors to pie chart points using Aspose.Cells .NET API | C# example for customizing pie chart slice colors from data in workbook | Aspose.Cells chart point FillFormat pattern solid color per category
// Tags: pie chart slice FillFormat customization Aspose.Cells | conditional slice coloring based on worksheet data C# | Aspose.Cells chart point area color assignment | set solid pattern fill for chart points .NET | Excel pie chart custom colors using Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace PieChartCustomSliceColors
{
    // The C# program creates a workbook, writes categories, values, and an importance column, adds a pie chart, binds the values and categories, calculates the chart, then loops through each chart point, reads the corresponding importance level, selects a color (red for high, orange for medium, green for low, gray otherwise), and applies the color via a solid FillFormat pattern to the slice before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate sample data:
                // Column A – Category name
                // Column B – Value
                // Column C – Importance (High, Medium, Low)
                // ------------------------------------------------------------
                string[] categories = { "Apples", "Bananas", "Cherries", "Dates", "Elderberries" };
                double[] values = { 30, 20, 25, 15, 10 };
                string[] importance = { "High", "Medium", "Low", "Medium", "High" };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(categories[i]);      // A column
                    sheet.Cells[i + 1, 1].PutValue(values[i]);        // B column
                    sheet.Cells[i + 1, 2].PutValue(importance[i]);   // C column
                }

                // Add a pie chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 5, 0, 25, 10);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data source for the series (values) and categories
                pieChart.NSeries.Add("B2:B6", true);          // Values range
                pieChart.NSeries.CategoryData = "A2:A6";      // Category names

                // Show data labels (value + category)
                pieChart.NSeries[0].DataLabels.ShowValue = true;
                pieChart.NSeries[0].DataLabels.ShowCategoryName = true;

                // Calculate the chart so that points are materialized
                pieChart.Calculate();

                // Iterate through each point (slice) and assign a custom color
                ChartPointCollection points = pieChart.NSeries[0].Points;
                for (int i = 0; i < points.Count; i++)
                {
                    ChartPoint point = points[i];

                    // Retrieve the importance for the current slice from column C
                    string imp = sheet.Cells[i + 2, 2].StringValue.Trim().ToLowerInvariant();

                    // Choose a color based on importance
                    Color sliceColor = imp switch
                    {
                        "high" => Color.Red,
                        "medium" => Color.Orange,
                        "low" => Color.Green,
                        _ => Color.Gray,
                    };

                    // Apply the color to the slice using PatternFill
                    point.Area.FillFormat.Pattern = FillPattern.Solid;
                    point.Area.FillFormat.PatternFill.ForegroundColor = sliceColor;
                    point.Area.FillFormat.PatternFill.BackgroundColor = Color.White; // optional background
                }

                // Save the workbook
                string outputPath = "PieChart_CustomSliceColors.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
