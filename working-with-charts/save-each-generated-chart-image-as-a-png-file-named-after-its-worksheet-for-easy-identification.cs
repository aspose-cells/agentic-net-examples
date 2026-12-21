// Title: Export charts from each worksheet to PNG files named after the worksheet using Aspose.Cells for .NET
// Common Searches: C# how to export Excel worksheet charts as PNG files with Aspose.Cells | Aspose.Cells save each chart in a workbook to separate PNG images named by sheet | batch export all charts from an Excel file to PNG using Aspose.Cells .NET API | generate file‑system safe filenames for chart images from worksheet names in C# | Aspose.Cells Chart.ToImage PNG example for multiple worksheets
// Tags: Aspose.Cells chart export PNG | worksheet chart image generation C# | safe file name creation for sheet titles | multiple chart extraction Aspose.Cells | Chart.ToImage method usage .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartImageExporter
{
    // The C# program loads an Excel workbook, iterates through every worksheet, and for each chart it creates a file‑system‑safe name based on the worksheet title, appends a chart index, and saves the chart as a PNG image using Aspose.Cells' Chart.ToImage method. All images are written to the source file's directory.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: ChartImageExporter.exe <input_excel_file>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" loaded successfully.");

                // Determine output directory (same as input file directory)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(inputPath)) ?? Directory.GetCurrentDirectory();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Skip worksheets without charts
                    if (sheet.Charts.Count == 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains no charts. Skipping.");
                        continue;
                    }

                    // Iterate through each chart in the worksheet
                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];

                        // Build a safe file name: <WorksheetName>_Chart<index>.png
                        string safeSheetName = MakeFileSystemSafe(sheet.Name);
                        string outputFileName = $"{safeSheetName}_Chart{i + 1}.png";
                        string outputPath = Path.Combine(outputDir, outputFileName);

                        // Export the chart as PNG
                        // Using the overload that accepts file name and ImageType
                        chart.ToImage(outputPath, ImageType.Png);

                        Console.WriteLine($"Chart {i + 1} from worksheet \"{sheet.Name}\" saved as \"{outputFileName}\".");
                    }
                }

                Console.WriteLine("All chart images have been exported.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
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
