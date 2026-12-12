// Title: C# example: read an Excel chart legend position and switch it to the opposite corner using Aspose.Cells
// Common Searches: how to get current legend position of an Excel chart using Aspose.Cells C# | Aspose.Cells C# change chart legend from left to right corner | programmatically move Excel chart legend to opposite side with Aspose.Cells | C# switch chart legend top to bottom using Aspose.Cells API | read and toggle chart legend position in .xlsx file with Aspose.Cells
// Tags: Aspose.Cells chart legend position API | C# Excel legend opposite corner | Aspose.Cells modify chart legend location | Excel workbook legend toggle with Aspose | Aspose.Cells legend position enum usage

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LegendPositionSwitcher
{
    // The sample loads an Excel workbook (or creates one if missing), ensures a chart exists, reads the chart's legend position via the Legend.Position property, computes the opposite corner (left↔right, top↔bottom), assigns the new position, and saves the workbook with the updated legend placement.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Try to load an existing workbook; if it does not exist, create a sample workbook with a chart
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one chart; if not, create one
                if (sheet.Charts.Count == 0)
                {
                    Console.WriteLine("No chart found in the worksheet. Adding a sample chart.");
                    AddSampleChart(sheet);
                }

                // Access the first chart
                Chart chart = sheet.Charts[0];

                // Access the legend of the chart
                Legend legend = chart.Legend;

                // Read the current legend position
                LegendPositionType currentPosition = legend.Position;
                Console.WriteLine($"Current legend position: {currentPosition}");

                // Determine the opposite corner position
                LegendPositionType newPosition = GetOppositePosition(currentPosition);
                Console.WriteLine($"Switching legend position to: {newPosition}");

                // Apply the new position
                legend.Position = newPosition;

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated legend position to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static LegendPositionType GetOppositePosition(LegendPositionType current)
        {
            switch (current)
            {
                case LegendPositionType.Left:
                    return LegendPositionType.Right;
                case LegendPositionType.Right:
                    return LegendPositionType.Left;
                case LegendPositionType.Top:
                    return LegendPositionType.Bottom;
                case LegendPositionType.Bottom:
                    return LegendPositionType.Top;
                default:
                    // For positions like TopRight or others, default to Right
                    return LegendPositionType.Right;
            }
        }

        /// <summary>
        /// Creates a new workbook with sample data and a simple column chart.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["A3"].PutValue("B");
            ws.Cells["A4"].PutValue("C");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["B3"].PutValue(20);
            ws.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 15);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Set an initial legend position
            chart.Legend.Position = LegendPositionType.Right;

            return wb;
        }

        /// <summary>
        /// Adds a simple column chart to the provided worksheet if none exists.
        /// </summary>
        private static void AddSampleChart(Worksheet ws)
        {
            // Ensure there is data to chart
            if (ws.Cells["A1"].Value == null)
            {
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("A");
                ws.Cells["A3"].PutValue("B");
                ws.Cells["A4"].PutValue("C");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["B3"].PutValue(20);
                ws.Cells["B4"].PutValue(30);
            }

            int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 15);
            Chart chart = ws.Charts[chartIdx];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
            chart.Legend.Position = LegendPositionType.Right;
        }
    }
}
