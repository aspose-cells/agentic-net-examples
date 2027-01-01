// Title: Removing trendlines from charts in an XLS workbook and exporting each chart to PNG with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells remove trendlines from chart series in an XLS workbook | Export chart to PNG after deleting trendlines using Aspose.Cells .NET | Save Excel97-2003 file without chart trendlines with Aspose.Cells C# | Iterate all worksheets and charts to clear trendlines in Aspose.Cells | Use reflection to access TrendlineCollection in Aspose.Cells C#
// Tags: chart trendline removal Aspose.Cells | chart image export PNG Aspose.Cells | trendline collection reflection Aspose.Cells | save XLS without trendlines Aspose.Cells | worksheet chart iteration Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// The example loads an XLS workbook, walks through every worksheet and chart, uses reflection to clear any TrendlineCollection on each series, exports each chart as a 300 dpi PNG image, and finally saves the workbook back to Excel97‑2003 format only if trendlines were removed.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputFile = "input.xls";
        string outputImageFile = "chart.png";
        string outputWorkbookFile = "output_without_trendlines.xls";

        // Verify input file exists
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);
            bool anyTrendlinesRemoved = false;

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                int sheetIndex = workbook.Worksheets.IndexOf(sheet);

                // Iterate through all charts in the worksheet
                foreach (Chart chart in sheet.Charts)
                {
                    int chartIndex = sheet.Charts.IndexOf(chart);

                    // Attempt to remove trendlines from each series (if supported)
                    try
                    {
                        foreach (Series series in chart.NSeries)
                        {
                            // The Trendlines property may not exist in older versions;
                            // use reflection to avoid compile‑time errors.
                            var trendlinesProp = series.GetType().GetProperty("Trendlines");
                            if (trendlinesProp != null)
                            {
                                var trendlines = trendlinesProp.GetValue(series) as TrendlineCollection;
                                if (trendlines != null && trendlines.Count > 0)
                                {
                                    trendlines.Clear();
                                    anyTrendlinesRemoved = true;
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Unable to remove trendlines for chart (Sheet {sheetIndex}, Chart {chartIndex}): {ex.Message}");
                    }

                    // Export the chart as an image after trendlines have been removed
                    ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Png,
                        HorizontalResolution = 300,
                        VerticalResolution = 300
                    };

                    // Build a unique filename for each chart
                    string baseName = Path.GetFileNameWithoutExtension(outputImageFile);
                    string ext = Path.GetExtension(outputImageFile);
                    string chartImagePath = $"{baseName}_Sheet{sheetIndex}_Chart{chartIndex}{ext}";

                    // Save chart image
                    chart.ToImage(chartImagePath, imgOptions);
                    Console.WriteLine($"Chart image saved to \"{chartImagePath}\".");
                }
            }

            // Save the workbook without trendlines if any were removed
            if (anyTrendlinesRemoved)
            {
                // Use Excel97To2003 format for .xls files
                workbook.Save(outputWorkbookFile, SaveFormat.Excel97To2003);
                Console.WriteLine($"Workbook saved without trendlines to \"{outputWorkbookFile}\".");
            }
            else
            {
                Console.WriteLine("No trendlines were found in the workbook; no changes saved.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}
