// Title: C# example: Get current chart category axis tick label direction and set it to horizontal with Aspose.Cells
// Common Searches: C# Aspose.Cells get current tick label direction of a chart axis | How to change chart category axis tick labels to horizontal using Aspose.Cells .NET | Aspose.Cells read TickLabels.DirectionType and modify it in a workbook | Set chart axis label orientation to horizontal in Aspose.Cells for .NET | Retrieve and update tick label direction of a column chart with Aspose.Cells C#
// Tags: Aspose.Cells chart tick label orientation C# | retrieve chart axis tick label direction Aspose.Cells | change category axis label direction to horizontal Aspose.Cells | Aspose.Cells workbook chart label direction example | C# Aspose.Cells modify tick label direction

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsTickLabelDirectionDemo
{
    // The sample loads or creates a workbook, accesses the first worksheet's chart, reads the current TickLabels.DirectionType of the category axis, logs it, changes the direction to Horizontal for better readability, and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be processed.
            // If the file does not exist, a sample workbook with a chart will be created.
            string workbookPath = "input.xlsx";

            Workbook workbook = null;

            try
            {
                if (File.Exists(workbookPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data and a chart
                    workbook = CreateSampleWorkbook();
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Created sample workbook and saved to \"{workbookPath}\".");
                }

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one chart; if not, add one.
                Chart chart = GetOrCreateChart(worksheet);

                // Retrieve the tick labels of the category (X) axis
                TickLabels tickLabels = chart.CategoryAxis.TickLabels;

                // Log the current direction
                ChartTextDirectionType currentDirection = tickLabels.DirectionType;
                Console.WriteLine($"Current TickLabels.DirectionType: {currentDirection}");

                // Change direction to Horizontal for better readability
                tickLabels.DirectionType = ChartTextDirectionType.Horizontal;
                Console.WriteLine("TickLabels.DirectionType set to Horizontal.");

                // Save the modified workbook
                string outputPath = "output.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance with data and a chart.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["A3"].PutValue("B");
            ws.Cells["A4"].PutValue("C");

            ws.Cells["B1"].PutValue("Value");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["B3"].PutValue(20);
            ws.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Optional: give the chart a title
            chart.Title.Text = "Sample Column Chart";

            return wb;
        }

        /// <summary>
        /// Retrieves the first chart on the worksheet or creates a new one if none exist.
        /// </summary>
        /// <param name="worksheet">The worksheet to inspect.</param>
        /// <returns>A Chart object ready for manipulation.</returns>
        private static Chart GetOrCreateChart(Worksheet worksheet)
        {
            if (worksheet.Charts.Count > 0)
            {
                return worksheet.Charts[0];
            }

            // No chart exists – create a default column chart.
            int chartIdx = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart newChart = worksheet.Charts[chartIdx];
            // Attempt to bind any existing data range if possible
            // (In this demo we simply leave it empty; the caller can set data later.)
            return newChart;
        }
    }
}
