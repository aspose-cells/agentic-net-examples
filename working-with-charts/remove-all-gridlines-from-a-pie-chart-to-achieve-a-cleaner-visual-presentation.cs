// Title: How to hide gridlines and borders on a pie chart using Aspose.Cells for .NET (C#)
// Common Searches: C# code to hide gridlines on a pie chart with Aspose.Cells | How to disable axis gridlines for a pie chart in Aspose.Cells .NET | Remove plot area border from a pie chart using Aspose.Cells C# example | Aspose.Cells hide chart area border for a cleaner pie chart | Aspose.Cells hide both major and minor gridlines on pie chart axes
// Tags: Aspose.Cells hide pie chart gridlines C# | Aspose.Cells remove chart axis gridlines .NET | Aspose.Cells hide plot area border C# | Aspose.Cells hide chart area border .NET | Aspose.Cells pie chart visual cleanup C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RemovePieChartGridlines
{
    // The example creates a workbook, adds sample data, inserts a pie chart, then hides major and minor gridlines on both value and category axes and disables the borders of the plot and chart areas, resulting in a clean pie chart saved as PieChart_NoGridlines.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pie chart
                // Column A – Category names
                // Column B – Values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(50);

                // Add a pie chart to the worksheet
                // Parameters: chart type, upper‑left row, upper‑left column, lower‑right row, lower‑right column
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 6, 0, 20, 8);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                pieChart.NSeries.Add("B2:B4", true);
                pieChart.NSeries.CategoryData = "A2:A4";

                // ------------------------------
                // Remove gridlines (if any)
                // ------------------------------
                // Pie charts do not display axes, but the Chart object still contains
                // CategoryAxis and ValueAxis objects. Hiding their grid‑line visibility
                // guarantees that no gridlines appear for any chart type.
                // Also hide the plot area and chart area borders for a cleaner look.

                // Hide major and minor gridlines on the value axis
                if (pieChart.ValueAxis != null)
                {
                    if (pieChart.ValueAxis.MajorGridLines != null)
                        pieChart.ValueAxis.MajorGridLines.IsVisible = false;
                    if (pieChart.ValueAxis.MinorGridLines != null)
                        pieChart.ValueAxis.MinorGridLines.IsVisible = false;
                }

                // Hide major and minor gridlines on the category axis
                if (pieChart.CategoryAxis != null)
                {
                    if (pieChart.CategoryAxis.MajorGridLines != null)
                        pieChart.CategoryAxis.MajorGridLines.IsVisible = false;
                    if (pieChart.CategoryAxis.MinorGridLines != null)
                        pieChart.CategoryAxis.MinorGridLines.IsVisible = false;
                }

                // Hide the border of the plot area (optional)
                if (pieChart.PlotArea?.Border != null)
                    pieChart.PlotArea.Border.IsVisible = false;

                // Hide the border of the chart area (optional)
                if (pieChart.ChartArea?.Border != null)
                    pieChart.ChartArea.Border.IsVisible = false;

                // Save the workbook to a file
                string outputPath = "PieChart_NoGridlines.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
