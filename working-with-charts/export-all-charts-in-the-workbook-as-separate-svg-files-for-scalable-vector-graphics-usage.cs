using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace ExportChartsToSvg
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExportChartsToSvg <workbook_path> [output_folder]");
                return;
            }

            string workbookPath = args[0];
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Determine output folder
            string outputFolder = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(workbookPath) ?? string.Empty, "SvgCharts");

            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output directory '{outputFolder}'. {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                int totalChartsExported = 0;

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through each chart in the worksheet
                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];

                        // Prepare image options for SVG output
                        ImageOrPrintOptions options = new ImageOrPrintOptions
                        {
                            ImageType = ImageType.Svg
                            // Optional: set a CSS prefix if needed
                            // SvgCssPrefix = "chart_"
                        };

                        // Build a safe file name: SheetName_ChartIndex.svg
                        string safeSheetName = MakeFileSystemSafe(sheet.Name);
                        string svgFileName = Path.Combine(outputFolder, $"{safeSheetName}_Chart{i + 1}.svg");

                        try
                        {
                            // Export the chart to SVG
                            chart.ToImage(svgFileName, options);
                            Console.WriteLine($"Exported chart {i + 1} from sheet '{sheet.Name}' to '{svgFileName}'.");
                            totalChartsExported++;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to export chart {i + 1} from sheet '{sheet.Name}': {ex.Message}");
                        }
                    }
                }

                if (totalChartsExported == 0)
                {
                    Console.WriteLine("No charts were found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Successfully exported {totalChartsExported} chart(s) to SVG files in '{outputFolder}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file system paths with an underscore.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}