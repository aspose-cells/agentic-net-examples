// Title: Create column, line, and pie charts on one worksheet to visualize project metrics using Aspose.Cells for .NET (C#)
// Common Searches: how to add a column chart and a line chart to the same sheet using Aspose.Cells C# | Aspose.Cells C# create multiple charts on one worksheet with data labels | C# generate project metrics Excel file with column, line and pie charts using Aspose.Cells | position multiple charts on a worksheet with Aspose.Cells .NET API | add data series and category data to charts in Aspose.Cells C# example
// Tags: Aspose.Cells multiple chart creation | C# column chart with Aspose.Cells | C# line chart with Aspose.Cells | C# pie chart with Aspose.Cells | Aspose.Cells chart layout customization | Aspose.Cells add data labels to series | Aspose.Cells export project metrics to XLSX

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace MultipleChartsDemo
{
    // The example creates a new workbook, populates it with monthly project data (tasks completed, budget spent, resource allocation), and adds three charts—a column chart for tasks, a line chart for budget, and a pie chart for allocation—each with titles, legends, data labels, and custom positioning, then saves the file as ProjectMetricsCharts.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // Populate sample project data
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Tasks Completed");
                sheet.Cells["C1"].PutValue("Budget Spent (k$)");
                sheet.Cells["D1"].PutValue("Resource Allocation (%)");

                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                int[] tasks = { 20, 35, 30, 45, 40, 55 };
                double[] budget = { 15.5, 22.3, 18.0, 25.7, 30.2, 28.9 };
                int[] allocation = { 30, 35, 25, 40, 45, 38 };

                for (int i = 0; i < months.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    sheet.Cells[row, 0].PutValue(months[i]);      // Column A
                    sheet.Cells[row, 1].PutValue(tasks[i]);       // Column B
                    sheet.Cells[row, 2].PutValue(budget[i]);      // Column C
                    sheet.Cells[row, 3].PutValue(allocation[i]);  // Column D
                }

                // -------------------------------------------------
                // 1. Column Chart – Tasks Completed per Month
                // -------------------------------------------------
                int colChartIndex = sheet.Charts.Add(ChartType.Column, 2, 5, 20, 15);
                Chart colChart = sheet.Charts[colChartIndex];
                colChart.Title.Text = "Tasks Completed per Month";
                colChart.NSeries.Add("B2:B7", true);
                colChart.NSeries.CategoryData = "A2:A7";
                colChart.Legend.Position = LegendPositionType.Bottom;
                // Show data labels for the first series
                colChart.NSeries[0].DataLabels.ShowValue = true;

                // -------------------------------------------------
                // 2. Line Chart – Budget Spent Over Time
                // -------------------------------------------------
                int lineChartIndex = sheet.Charts.Add(ChartType.Line, 22, 5, 40, 15);
                Chart lineChart = sheet.Charts[lineChartIndex];
                lineChart.Title.Text = "Budget Spent Over Time (k$)";
                lineChart.NSeries.Add("C2:C7", true);
                lineChart.NSeries.CategoryData = "A2:A7";
                lineChart.Legend.Position = LegendPositionType.Bottom;
                lineChart.NSeries[0].DataLabels.ShowValue = true;

                // Customize line appearance (marker customization removed for compatibility)
                Series lineSeries = lineChart.NSeries[0];
                // If marker customization is supported in your version, you can uncomment the following lines:
                // lineSeries.Marker.Type = MarkerType.Circle;
                // lineSeries.Marker.Size = 8;
                // lineSeries.Marker.Area.ForegroundColor = Color.DarkBlue;
                // lineSeries.Marker.Area.BackgroundColor = Color.LightBlue;

                // -------------------------------------------------
                // 3. Pie Chart – Resource Allocation Distribution
                // -------------------------------------------------
                int pieChartIndex = sheet.Charts.Add(ChartType.Pie, 2, 20, 20, 30);
                Chart pieChart = sheet.Charts[pieChartIndex];
                pieChart.Title.Text = "Resource Allocation Distribution";
                pieChart.NSeries.Add("D2:D7", true);
                pieChart.NSeries.CategoryData = "A2:A7";
                pieChart.Legend.Position = LegendPositionType.Right;
                // Show data labels with percentage and category name
                pieChart.NSeries[0].DataLabels.ShowValue = true;
                pieChart.NSeries[0].DataLabels.ShowPercentage = true;
                pieChart.NSeries[0].DataLabels.ShowCategoryName = true;

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "ProjectMetricsCharts.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating charts:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
