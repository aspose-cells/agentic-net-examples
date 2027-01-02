using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;      // For ImageType enum
using Aspose.Cells.Rendering;   // For ImageOrPrintOptions

namespace ExtractChartsToSvg
{
    class Program
    {
        /// <summary>
        /// Extracts every chart from the specified workbook and saves each as an SVG file
        /// into the designated subfolder.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel workbook (required).
        /// args[1] - Path to the output folder where SVG files will be stored (optional).
        ///           If omitted, a folder named "ChartsSvg" will be created next to the workbook.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExtractChartsToSvg <workbookPath> [outputFolder]");
                return;
            }

            string workbookPath = args[0];
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Determine output folder
            string outputFolder = (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory, "ChartsSvg");

            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output folder '{outputFolder}'. {ex.Message}");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Failed to load workbook. {ex.Message}");
                return;
            }

            int totalCharts = 0;

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through all charts in the current worksheet
                for (int i = 0; i < sheet.Charts.Count; i++)
                {
                    Chart chart = sheet.Charts[i];

                    // Build a safe file name
                    string chartName = chart.Name;
                    if (string.IsNullOrWhiteSpace(chartName))
                    {
                        chartName = $"Sheet{sheet.Index}_Chart{i}";
                    }

                    // Replace invalid filename characters
                    foreach (char c in Path.GetInvalidFileNameChars())
                    {
                        chartName = chartName.Replace(c, '_');
                    }

                    string svgPath = Path.Combine(outputFolder, $"{chartName}.svg");

                    // Configure image options for SVG output
                    ImageOrPrintOptions options = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Svg   // Aspose.Cells.Drawing.ImageType
                    };

                    try
                    {
                        // Export chart to SVG file
                        chart.ToImage(svgPath, options);
                        Console.WriteLine($"Exported chart '{chartName}' to '{svgPath}'.");
                        totalCharts++;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Failed to export chart '{chartName}'. {ex.Message}");
                    }
                }
            }

            Console.WriteLine($"Finished. Total charts exported: {totalCharts}");
        }
    }
}