using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartManipulation
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook. If the file does not exist we will create a workbook with sample data.
                string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data and a default chart
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Console.WriteLine("Created a new workbook with sample data.");

                    // Populate sample data
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    for (int i = 2; i <= 6; i++)
                    {
                        sheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                        sheet.Cells[$"B{i}"].PutValue(i * 10);
                    }

                    // Add a simple column chart (will be replaced later)
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B6", true);
                    chart.NSeries.CategoryData = "A2:A6";

                    Console.WriteLine("Added a default column chart to the workbook.");
                }

                // Assume we work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one chart; if not, create one
                if (worksheet.Charts.Count == 0)
                {
                    int chartIdx = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                    Chart newChart = worksheet.Charts[chartIdx];
                    newChart.NSeries.Add("B2:B6", true);
                    newChart.NSeries.CategoryData = "A2:A6";
                    Console.WriteLine("No existing chart found. Created a new chart for manipulation.");
                }

                // Work with the first chart in the worksheet
                Chart targetChart = worksheet.Charts[0];

                // Change chart type to a 3‑D cone chart
                targetChart.Type = ChartType.Cone;
                Console.WriteLine("Chart type changed to Cone (3‑D).");

                // Adjust Z‑axis depth and rotation for better perspective.
                // Note: In some Aspose.Cells versions the PlotArea properties Depth, RotationX, and RotationY are not available.
                // If supported, you can uncomment the following lines:
                // targetChart.PlotArea.Depth = 30;        // Increase depth
                // targetChart.PlotArea.RotationX = 20;    // Tilt forward/backward
                // targetChart.PlotArea.RotationY = 30;    // Rotate around vertical axis

                // Save the modified workbook
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}