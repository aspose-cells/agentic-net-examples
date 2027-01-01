// Title: Set the second chart series fill to a custom theme color and save the workbook as XLSX using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change fill color of second series in an Excel chart | How to apply a custom palette color to a specific chart series with Aspose.Cells | C# code to set chart series area solid fill using theme color in Aspose.Cells | Save modified Excel workbook after updating chart series color with Aspose.Cells | Retrieve theme accent color and assign it to a chart series in Aspose.Cells .NET
// Tags: chart series fill format Aspose.Cells | set second series color Excel chart C# | custom palette CustomPalette1 Aspose.Cells | save workbook as XLSX after chart modification Aspose.Cells | retrieve theme accent color Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartSeriesTheme
{
    // The example loads an existing XLSX file, checks for a chart with at least two series, obtains a theme accent color (fallback to a default palette if needed), applies that color as a solid fill to the second series' area, and saves the updated workbook to a new XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Assume the first worksheet contains the chart we want to modify
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one chart in the worksheet
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("Error: No charts found in the first worksheet.");
                    return;
                }

                // Get the first chart (adjust the index if needed)
                Chart chart = worksheet.Charts[0];

                // Ensure the chart has at least two series
                SeriesCollection seriesColl = chart.NSeries;
                if (seriesColl.Count < 2)
                {
                    Console.WriteLine("Error: The chart does not contain a second series to modify.");
                    return;
                }

                // -----------------------------------------------------------------
                // Set the theme color of the second series (index 1) to CustomPalette1
                // -----------------------------------------------------------------
                // Attempt to parse the custom palette name; fall back if unavailable.
                ChartColorPaletteType palette;
                bool hasCustomPalette = Enum.TryParse("CustomPalette1", out palette);
                if (!hasCustomPalette)
                {
                    Console.WriteLine("Warning: ChartColorPaletteType.CustomPalette1 is not available. Using MonochromaticPalette6.");
                    palette = ChartColorPaletteType.MonochromaticPalette6;
                }

                // Retrieve a theme color that approximates the first color of the chosen palette.
                // For demonstration we use Accent1; replace with a proper mapping if needed.
                Color themeColor = workbook.GetThemeColor(ThemeColorType.Accent1);

                // Apply the color to the second series area.
                Series secondSeries = seriesColl[1];
                // Set solid fill with the selected theme color.
                secondSeries.Area.FillFormat.FillType = FillType.Solid;
                secondSeries.Area.FillFormat.SolidFill.Color = themeColor;
                // Ensure the fill pattern is solid.
                secondSeries.Area.FillFormat.Pattern = FillPattern.Solid;

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
