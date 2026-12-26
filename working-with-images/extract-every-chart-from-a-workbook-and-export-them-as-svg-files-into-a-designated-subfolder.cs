using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ExtractChartsToSvg
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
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
            string outputFolder = args.Length >= 2
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(workbookPath) ?? Directory.GetCurrentDirectory(), "ChartsSvg");

            try
            {
                // Ensure the output directory exists
                Directory.CreateDirectory(outputFolder);
                Console.WriteLine($"Output folder: {outputFolder}");

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                int totalCharts = 0;

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through each chart in the worksheet
                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];

                        // Prepare a safe file name: WorksheetName_ChartIndex.svg
                        string safeSheetName = MakeFileSystemSafe(sheet.Name);
                        string fileName = $"{safeSheetName}_Chart{i + 1}.svg";
                        string fullPath = Path.Combine(outputFolder, fileName);

                        try
                        {
                            // Configure image options for SVG output
                            ImageOrPrintOptions options = new ImageOrPrintOptions
                            {
                                ImageType = ImageType.Svg,
                                HorizontalResolution = 96,
                                VerticalResolution = 96
                            };

                            // Export the chart to SVG
                            chart.ToImage(fullPath, options);
                            Console.WriteLine($"Exported chart '{chart.Name}' from sheet '{sheet.Name}' to '{fullPath}'.");
                            totalCharts++;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to export chart '{chart.Name}' from sheet '{sheet.Name}': {ex.Message}");
                        }
                    }
                }

                if (totalCharts == 0)
                {
                    Console.WriteLine("No charts were found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Successfully exported {totalCharts} chart(s) to SVG.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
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