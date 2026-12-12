// Title: Retrieve chart title position and convert its ratio to 1/4000 units with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get chart title X and Y offsets in 1/4000 units | How to convert XRatioToChart and YRatioToChart to 4000‑unit values with Aspose.Cells | Make chart title visible before reading its properties using Aspose.Cells | Retrieve chart title text and position information with Aspose.Cells in .NET | Log chart title position and ratio values to console using Aspose.Cells
// Tags: Aspose.Cells chart title position offsets | Aspose.Cells title ratio to 4000 units conversion | Aspose.Cells ensure chart title visibility | Aspose.Cells read XRatioToChart property | Aspose.Cells log title coordinates C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartTitlePositionDemo
{
    // The example loads an Excel workbook with Aspose.Cells, accesses the first chart on the first worksheet, ensures the chart title is visible, reads its X and Y offsets (in 1/4000 units) and the corresponding XRatioToChart/YRatioToChart values, converts those ratios back to 1/4000‑unit integers, and writes the title text and all position data to the console.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the first worksheet.");
                    return;
                }

                Chart chart = worksheet.Charts[0];
                Title title = chart.Title;

                // Ensure the title is visible so its properties can be accessed.
                if (!title.IsVisible)
                {
                    Console.WriteLine("Chart title is not visible. Making it visible.");
                    title.IsVisible = true;
                }

                // Position in 1/4000 units (X and Y offsets).
                int positionXUnits = title.X; // Horizontal offset.
                int positionYUnits = title.Y; // Vertical offset.

                // Position ratios (fraction of chart area).
                double positionXRatio = title.XRatioToChart;
                double positionYRatio = title.YRatioToChart;

                // Convert ratios back to 1/4000 units.
                int convertedXUnits = (int)Math.Round(positionXRatio * 4000);
                int convertedYUnits = (int)Math.Round(positionYRatio * 4000);

                Console.WriteLine("=== Chart Title Position Information ===");
                Console.WriteLine($"Chart Title Text          : {title.Text}");
                Console.WriteLine($"X Position (1/4000 units) : {positionXUnits}");
                Console.WriteLine($"Y Position (1/4000 units) : {positionYUnits}");
                Console.WriteLine($"X Ratio (0‑1)             : {positionXRatio}");
                Console.WriteLine($"Y Ratio (0‑1)             : {positionYRatio}");
                Console.WriteLine($"Converted X Ratio → Units : {convertedXUnits}");
                Console.WriteLine($"Converted Y Ratio → Units : {convertedYUnits}");
                Console.WriteLine("========================================");

                // Optional: Save if modifications were made.
                // workbook.Save("output.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
