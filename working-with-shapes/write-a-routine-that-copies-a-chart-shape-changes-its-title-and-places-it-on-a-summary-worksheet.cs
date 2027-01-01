using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartCopyExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load or create the workbook
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data and a chart
                    workbook = new Workbook();
                    Worksheet sourceSheet = workbook.Worksheets[0];
                    sourceSheet.Name = "Data";

                    // Populate sample data
                    sourceSheet.Cells["A1"].PutValue("Category");
                    sourceSheet.Cells["B1"].PutValue("Value");
                    sourceSheet.Cells["A2"].PutValue("A");
                    sourceSheet.Cells["A3"].PutValue("B");
                    sourceSheet.Cells["A4"].PutValue("C");
                    sourceSheet.Cells["B2"].PutValue(10);
                    sourceSheet.Cells["B3"].PutValue(20);
                    sourceSheet.Cells["B4"].PutValue(30);

                    // Add a chart to the source sheet
                    int chartIndex = sourceSheet.Charts.Add(ChartType.Column, 5, 0, 20, 5);
                    Chart sourceChart = sourceSheet.Charts[chartIndex];
                    sourceChart.NSeries.Add("B2:B4", true);
                    sourceChart.NSeries.CategoryData = "A2:A4";
                    sourceChart.Title.Text = "Original Chart";

                    // Save the generated input file for reference
                    workbook.Save(inputPath);
                    Console.WriteLine($"Created sample workbook and saved as \"{inputPath}\".");
                }

                // Get the source worksheet that contains the chart
                Worksheet sourceWorksheet = workbook.Worksheets["Data"];
                if (sourceWorksheet == null)
                {
                    Console.WriteLine("Source worksheet \"Data\" not found.");
                    return;
                }

                // Ensure there is at least one chart
                if (sourceWorksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found on the source worksheet.");
                    return;
                }

                // Get the first chart and its ChartShape
                Chart originalChart = sourceWorksheet.Charts[0];
                ChartShape originalChartShape = originalChart.ChartObject;

                // Create or get the summary worksheet
                const string summarySheetName = "Summary";
                Worksheet summaryWorksheet = workbook.Worksheets[summarySheetName];
                if (summaryWorksheet == null)
                {
                    summaryWorksheet = workbook.Worksheets.Add(summarySheetName);
                }

                // Determine placement for the copied chart (row, column) – zero‑based indices
                int targetRow = 2;
                int targetColumn = 2;

                try
                {
                    // Copy the chart shape to the summary worksheet
                    Shape copiedShape = summaryWorksheet.Shapes.AddCopy(
                        originalChartShape,
                        targetRow,
                        targetColumn,
                        originalChartShape.Height,
                        originalChartShape.Width);

                    if (copiedShape is ChartShape copiedChartShape)
                    {
                        // Change the title of the copied chart
                        copiedChartShape.Chart.Title.Text = "Summary Chart";

                        // Optionally adjust position to match the original
                        copiedChartShape.Top = originalChartShape.Top;
                        copiedChartShape.Left = originalChartShape.Left;
                    }
                    else
                    {
                        Console.WriteLine("The copied shape is not a ChartShape. Unable to modify chart title.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error while copying the chart shape:");
                    Console.WriteLine(ex.Message);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with copied chart as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}