// Title: Create a progress‑bar chart in Aspose.Cells for .NET by binding task progress percentages from a worksheet column
// Common Searches: Aspose.Cells C# bind worksheet column to bar chart series for a progress bar | How to show task progress percentages inside bars using Aspose.Cells .NET | Create an Excel progress bar chart from cell data with Aspose.Cells example | Aspose.Cells chart data labels formatted as percentage from cell range | Generate a progress‑bar style bar chart in C# using Aspose.Cells
// Tags: chart series binding from worksheet range Aspose.Cells | progress bar visualization using Aspose.Cells bar chart | data label percentage format Aspose.Cells .NET | Aspose.Cells bar chart creation from cell values | recalculate chart after data binding Aspose.Cells | save workbook as XLSX with progress chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ProgressBarChartDemo
{
    // The sample creates a new workbook, writes task names and their progress percentages (as fractions) into columns A and B, adds a bar chart, binds the B2:B6 range as the series values and A2:A6 as categories, configures data labels to display percentages inside the bars, recalculates the chart, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ProgressBarChart.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                string[] tasks = { "Design", "Development", "Testing", "Deployment", "Documentation" };
                double[] progress = { 80, 45, 0, 20, 100 };

                // Write headers
                sheet.Cells["A1"].PutValue("Task");
                sheet.Cells["B1"].PutValue("Progress (%)");

                // Write data rows (store progress as fraction for chart)
                for (int i = 0; i < tasks.Length; i++)
                {
                    int row = i + 2; // Data starts from row 2
                    sheet.Cells[row, 0].PutValue(tasks[i]);               // Column A
                    sheet.Cells[row, 1].PutValue(progress[i] / 100.0);    // Column B (0‑1)
                }

                // Add a bar chart (acts as a progress‑bar visualisation)
                int chartIndex = sheet.Charts.Add(ChartType.Bar, 8, 0, 23, 6);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Project Progress";

                // Bind the data range to the chart
                chart.NSeries.Add("B2:B6", true);          // Values
                chart.NSeries.CategoryData = "A2:A6";      // Categories (task names)

                // Configure data labels to show percentage values
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = true;
                series.DataLabels.NumberFormat = "0%";
                series.DataLabels.Position = LabelPositionType.InsideEnd;

                // Recalculate the chart
                chart.Calculate();

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
