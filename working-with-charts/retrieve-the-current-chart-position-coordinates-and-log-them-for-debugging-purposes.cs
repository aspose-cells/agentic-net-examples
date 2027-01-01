// Title: Read and log Excel chart shape and plot area coordinates using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get chart X and Y position in worksheet | How to obtain chart shape dimensions with Aspose.Cells .NET | Retrieve plot area coordinates of an Excel chart using Aspose.Cells | Debug Excel chart placement by logging chart object size in C# | C# code to read chart object location from an .xlsx file with Aspose.Cells
// Tags: Aspose.Cells chart shape position | Aspose.Cells plot area coordinates | C# retrieve chart dimensions | Excel chart placement debugging | Aspose.Cells iterate worksheet charts

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartPositionDemo
{
    // The example loads an Excel workbook, iterates through each worksheet and its charts, extracts the ChartShape X, Y, Width, and Height as well as the PlotArea X, Y, Width, and Height, and writes these coordinate values to the console for debugging purposes.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains charts.
            // Adjust the file name/path as needed for your environment.
            string inputFile = "ChartSample.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"[Error] Input file not found: {Path.GetFullPath(inputFile)}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"[Info] Loaded workbook \"{inputFile}\" successfully.");

                // Iterate through all worksheets.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // If the worksheet has no charts, skip it.
                    if (worksheet.Charts == null || worksheet.Charts.Count == 0)
                    {
                        Console.WriteLine($"[Info] Worksheet \"{worksheet.Name}\" contains no charts.");
                        continue;
                    }

                    Console.WriteLine($"[Info] Processing worksheet \"{worksheet.Name}\" with {worksheet.Charts.Count} chart(s).");

                    // Iterate through each chart in the worksheet.
                    for (int i = 0; i < worksheet.Charts.Count; i++)
                    {
                        Chart chart = worksheet.Charts[i];

                        // The ChartShape (ChartObject) holds the position and size of the chart on the sheet.
                        ChartShape chartShape = chart.ChartObject;

                        // Retrieve position and size (units are points; 1 point = 1/72 inch).
                        double chartX = chartShape.X;
                        double chartY = chartShape.Y;
                        double chartWidth = chartShape.Width;
                        double chartHeight = chartShape.Height;

                        // Retrieve PlotArea coordinates as well (optional, but often useful for debugging).
                        PlotArea plotArea = chart.PlotArea;
                        double plotX = plotArea.X;
                        double plotY = plotArea.Y;
                        double plotWidth = plotArea.Width;
                        double plotHeight = plotArea.Height;

                        // Log the retrieved values.
                        Console.WriteLine($"[Debug] Worksheet: \"{worksheet.Name}\", Chart Index: {i}");
                        Console.WriteLine($"        ChartObject Position -> X: {chartX}, Y: {chartY}, Width: {chartWidth}, Height: {chartHeight}");
                        Console.WriteLine($"        PlotArea Position   -> X: {plotX}, Y: {plotY}, Width: {plotWidth}, Height: {plotHeight}");
                    }
                }
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.WriteLine($"[Error] An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
