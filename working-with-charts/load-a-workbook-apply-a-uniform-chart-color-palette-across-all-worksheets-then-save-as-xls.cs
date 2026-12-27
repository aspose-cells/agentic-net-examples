using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ApplyUniformChartPalette
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   args[0] - Path to the source workbook (any supported format, e.g., .xlsx)
        ///   args[1] - Path where the resulting .xls file will be saved
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ApplyUniformChartPalette <inputWorkbookPath> <outputXlsPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook (auto-detect format)
                Workbook workbook = new Workbook(inputPath);

                // Define a uniform palette (adjust colors as needed)
                Color[] uniformPalette = new Color[]
                {
                    Color.FromArgb(0, 112, 192),   // Blue
                    Color.FromArgb(255, 192, 0),   // Orange
                    Color.FromArgb(112, 173, 71),  // Green
                    Color.FromArgb(255, 0, 0),     // Red
                    Color.FromArgb(128, 0, 128),   // Purple
                    Color.FromArgb(0, 176, 80),    // Light Green
                    Color.FromArgb(255, 0, 255),   // Magenta
                    Color.FromArgb(0, 0, 0)        // Black (fallback)
                };

                // Iterate through all worksheets and their charts
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Chart chart in sheet.Charts)
                    {
                        try
                        {
                            // Apply the uniform palette to each series in the chart
                            for (int i = 0; i < chart.NSeries.Count; i++)
                            {
                                Color seriesColor = uniformPalette[i % uniformPalette.Length];

                                // Set fill color (Area) for the series
                                chart.NSeries[i].Area.ForegroundColor = seriesColor;

                                // Set line (border) color for the series
                                chart.NSeries[i].Border.Color = seriesColor;
                            }

                            // Set a neutral plot area background if available
                            if (chart.PlotArea?.Area != null)
                            {
                                chart.PlotArea.Area.ForegroundColor = Color.White;
                            }
                        }
                        catch (Exception exChart)
                        {
                            Console.WriteLine($"Error processing chart on sheet '{sheet.Name}': {exChart.Message}");
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Prepare save options for XLS format
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    MatchColor = true,            // Match to the 56‑color XLS palette
                    RefreshChartCache = true      // Refresh chart cache with new colors
                };

                // Save the workbook as XLS
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully as XLS to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}