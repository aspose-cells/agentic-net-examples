// Title: How to verify that Chart.ToImage throws an exception when exporting a chart without a data source using Aspose.Cells for .NET
// Common Searches: Aspose.Cells Chart.ToImage throws exception when no data source is set in C# | how to catch missing data source error while exporting chart to PNG using Aspose.Cells | verify that chart export fails if data source is not defined in .NET workbook | example of handling Aspose.Cells chart export exception for empty data source | what exception does Aspose.Cells raise when exporting a chart without data source
// Tags: Chart.ToImage error handling Aspose.Cells | export chart to PNG without data source C# | Aspose.Cells missing chart data source exception | validate chart data source before export .NET | catch Aspose.Cells chart export exception

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing; // For ImageType enum

namespace ExportChartWithoutDataSource
{
    // The sample creates a workbook, adds a column chart without assigning any data source, and attempts to export the chart to a PNG file using Chart.ToImage. It demonstrates catching the expected exception that indicates the chart lacks a data source.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a chart to the worksheet but do NOT set any data source for it
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            Chart chart = worksheet.Charts[chartIndex];

            // Attempt to export the chart to an image file.
            // Since no data source has been defined, Aspose.Cells should throw an exception.
            try
            {
                // Export the chart to a PNG image file
                chart.ToImage("ExportedChart.png", ImageType.Png);

                // If we reach this line, the export succeeded unexpectedly.
                Console.WriteLine("Chart exported successfully (unexpected).");
            }
            catch (Exception ex)
            {
                // Expected path: an exception indicating that the chart has no data source.
                Console.WriteLine("Expected exception caught while exporting chart without data source:");
                Console.WriteLine($"Exception Type: {ex.GetType().FullName}");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // Keep console window open when running from an IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
