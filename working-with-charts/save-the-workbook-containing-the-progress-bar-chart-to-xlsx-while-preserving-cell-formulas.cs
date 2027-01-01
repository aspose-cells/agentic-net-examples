// Title: How to save an Aspose.Cells workbook with a stacked bar progress chart to XLSX without losing formulas (C#)
// Common Searches: asp.net c# how to keep formulas when saving an Aspose.Cells workbook to xlsx | create a stacked bar progress chart with Aspose.Cells and export to xlsx | aspose.cells export workbook with chart without losing cell formulas | display percentage values on stacked bar chart data labels using Aspose.Cells | save workbook containing formula cells and chart as xlsx using Aspose.Cells
// Tags: xlsx export with formula retention aspose.cells | task progress stacked bar chart aspose.cells c# | percentage data labels on chart aspose.cells | worksheet formula cell insertion aspose.cells | chart workbook serialization to xlsx aspose.cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;   // Required for ChartType and Chart classes

namespace ProgressBarChartSave
{
    // The example creates a new workbook, adds task names, completion values and a formula that builds a percentage string, generates a stacked bar chart to visualize progress with percentage data labels, and saves the workbook as an XLSX file while preserving all cell formulas.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Progress";

                // -------------------------------------------------
                // Populate sample data with formulas.
                // -------------------------------------------------
                // Header row.
                sheet.Cells["A1"].PutValue("Task");
                sheet.Cells["B1"].PutValue("Completion");
                sheet.Cells["C1"].PutValue("Percent Text");

                // Sample tasks and completion values (as fractions).
                string[] tasks = { "Design", "Development", "Testing", "Deployment" };
                double[] completions = { 0.75, 0.40, 0.20, 0.0 };

                for (int i = 0; i < tasks.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2.
                    sheet.Cells[$"A{row}"].PutValue(tasks[i]);          // Task name.
                    sheet.Cells[$"B{row}"].PutValue(completions[i]);   // Numeric completion.

                    // Formula that converts the numeric value to a percentage string, e.g., "75%".
                    sheet.Cells[$"C{row}"].Formula = $"=B{row}*100 & \"%\"";
                }

                // -------------------------------------------------
                // Add a stacked bar chart that visually acts as a progress bar.
                // -------------------------------------------------
                // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column.
                int chartIndex = sheet.Charts.Add(ChartType.BarStacked, 1, 0, 15, 5);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Task Progress";

                // Use column B (Completion) as the series values.
                chart.NSeries.Add("B2:B5", true);
                // Use column A (Task) as the category (X‑axis) labels.
                chart.NSeries.CategoryData = "A2:A5";

                // Show the numeric value on each bar as a percentage.
                chart.NSeries[0].DataLabels.ShowValue = true;
                chart.NSeries[0].DataLabels.NumberFormat = "0%";

                // -------------------------------------------------
                // Save the workbook to XLSX while preserving all formulas.
                // -------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "ProgressBarChart.xlsx");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
