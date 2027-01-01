// Title: Batch export all charts from an Excel workbook to individual PNG files with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export each chart in a workbook to separate PNG files | How to loop through worksheets and save charts as images using Aspose.Cells | Create filesystem‑safe file names when exporting Excel charts to PNG in .NET | Set image resolution for chart export with Aspose.Cells ImageOrPrintOptions | Command‑line tool to extract all charts from an Excel file to PNG using Aspose.Cells
// Tags: Aspose.Cells chart export to PNG | batch export Excel charts .NET | iterate worksheets and charts C# | filesystem safe chart image naming | ImageOrPrintOptions chart resolution

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportChartsToPng
{
    // A C# console utility that accepts an Excel workbook path and an output folder, loads the workbook with Aspose.Cells, iterates through every worksheet and each chart it contains, generates a filesystem‑safe filename for each chart, and uses Chart.ToImage with ImageOrPrintOptions to save every chart as an individual PNG file. The program logs successes, handles missing files or directories, and reports the total number of exported charts.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportChartsToPng <inputWorkbookPath> <outputFolderPath>");
                return;
            }

            string workbookPath = args[0];
            string outputFolder = args[1];

            // Verify that the workbook file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output directory \"{outputFolder}\". {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                int chartCounter = 0;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the current worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        chartCounter++;

                        // Prepare a unique file name for each chart
                        string safeSheetName = MakeFileSystemSafe(sheet.Name);
                        string chartFileName = Path.Combine(
                            outputFolder,
                            $"Chart_{chartCounter}_{safeSheetName}.png");

                        // Set image export options (resolution etc. can be set here if needed)
                        ImageOrPrintOptions imgOptions = new ImageOrPrintOptions();
                        // imgOptions.HorizontalResolution = 300;
                        // imgOptions.VerticalResolution = 300;
                        // imgOptions.Transparent = true;

                        try
                        {
                            // Export the chart to PNG
                            chart.ToImage(chartFileName, imgOptions);
                            Console.WriteLine($"Exported chart #{chartCounter} from sheet \"{sheet.Name}\" to \"{chartFileName}\"");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to export chart #{chartCounter} from sheet \"{sheet.Name}\": {ex.Message}");
                        }
                    }
                }

                if (chartCounter == 0)
                {
                    Console.WriteLine("No charts were found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Successfully exported {chartCounter} chart(s).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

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
