// Title: Export an Excel chart to a PNG image and save it to a folder using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export chart as PNG to specific folder | How to save an Excel chart as a PNG file with Aspose.Cells .NET | Aspose.Cells Chart.ToImage example for PNG output | Programmatically render a worksheet chart to PNG using Aspose.Cells | Create a sample workbook and export its chart to PNG in C#
// Tags: Aspose.Cells chart export PNG | Chart.ToImage method C# | Excel chart rendering to image Aspose | Save chart image to output directory .NET | Create sample workbook with chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook (or generates one with sample data if missing), obtains the first chart on the first worksheet—or adds a new column chart—then uses the Chart.ToImage method to render the chart as a PNG file saved to a designated output folder, with error handling for robustness.
class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputFolder = "output";
        string outputImagePath = Path.Combine(outputFolder, "ChartImage.png");

        try
        {
            // Ensure the output directory exists
            Directory.CreateDirectory(outputFolder);

            // Load an existing workbook or create a sample one if the file is missing
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = CreateSampleWorkbookWithChart();
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
            }

            // Work with the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Retrieve the first chart; if none exists, add a new one
            Chart chart = null;
            if (sheet.Charts.Count > 0)
            {
                chart = sheet.Charts[0];
                Console.WriteLine("Existing chart found in the worksheet.");
            }
            else
            {
                Console.WriteLine("No chart found. Adding a new column chart.");
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                chart = sheet.Charts[chartIndex];
                PopulateChartData(sheet, chart);
            }

            // Export the chart to a PNG file
            chart.ToImage(outputImagePath, ImageType.Png);
            Console.WriteLine($"Chart exported successfully to \"{outputImagePath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    // Creates a workbook with sample data and a chart (used when no input file exists)
    private static Workbook CreateSampleWorkbookWithChart()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Sample data
        ws.Cells["A1"].PutValue("Category");
        ws.Cells["B1"].PutValue("Value");
        ws.Cells["A2"].PutValue("Apple");
        ws.Cells["B2"].PutValue(120);
        ws.Cells["A3"].PutValue("Orange");
        ws.Cells["B3"].PutValue(80);
        ws.Cells["A4"].PutValue("Banana");
        ws.Cells["B4"].PutValue(150);

        // Add a column chart
        int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
        Chart ch = ws.Charts[chartIdx];
        ch.NSeries.Add("B2:B4", true);
        ch.NSeries.CategoryData = "A2:A4";

        return wb;
    }

    // Populates data for a newly added chart (ensures the chart has something to render)
    private static void PopulateChartData(Worksheet ws, Chart chart)
    {
        ws.Cells["A1"].PutValue("Category");
        ws.Cells["B1"].PutValue("Value");
        ws.Cells["A2"].PutValue("Apple");
        ws.Cells["B2"].PutValue(120);
        ws.Cells["A3"].PutValue("Orange");
        ws.Cells["B3"].PutValue(80);
        ws.Cells["A4"].PutValue("Banana");
        ws.Cells["B4"].PutValue(150);

        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";
    }
}
