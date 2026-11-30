// Title: Export all charts from multiple XLSX workbooks to PNG using Aspose.Cells with Spanish (es-ES) culture in C#
// Common Searches: C# code to batch export charts from XLSX files to PNG with Aspose.Cells and set Spanish culture | How to apply es-ES CultureInfo when converting Excel charts to images using Aspose.Cells | Iterate through worksheets and charts in a folder of Excel files and save each chart as PNG in C# | Aspose.Cells export chart images from multiple workbooks with locale‑specific number formats | Generate safe filenames for exported Excel chart PNGs in a batch process
// Tags: process multiple Excel workbooks Aspose.Cells C# | apply Spanish locale to workbook Aspose.Cells | export chart as PNG Aspose.Cells API | iterate worksheets and charts Aspose.Cells | sanitize sheet name for filenames C#

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace BatchChartExport
{
    // The sample reads every .xlsx file in a given input folder, loads each workbook with Aspose.Cells, sets the workbook's CultureInfo to Spanish (es-ES), walks through all worksheets and their charts, and saves each chart as a PNG image to a specified output directory. File names are made safe for the file system, the output folder is created if missing, and the program logs progress and any errors encountered.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the folder containing source XLSX files.
        /// args[1] - Path to the folder where PNG images will be saved.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchChartExport <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure the output directory exists
            Directory.CreateDirectory(outputFolder);

            // Get all .xlsx files (non-recursive)
            string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine("No XLSX files found in the specified input folder.");
                return;
            }

            Console.WriteLine($"Found {xlsxFiles.Length} XLSX file(s). Starting processing...");

            foreach (string filePath in xlsxFiles)
            {
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipping): {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Apply Spanish (Spain) culture to the workbook settings
                    workbook.Settings.CultureInfo = new CultureInfo("es-ES");

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        int chartCounter = 0; // local counter for charts in this sheet

                        // Iterate through each chart in the worksheet
                        foreach (Chart chart in sheet.Charts)
                        {
                            chartCounter++;
                            try
                            {
                                // Build a unique file name for the chart image
                                string safeSheetName = MakeFileSystemSafe(sheet.Name);
                                string chartFileName = $"{Path.GetFileNameWithoutExtension(filePath)}_{safeSheetName}_Chart{chartCounter}.png";
                                string chartOutputPath = Path.Combine(outputFolder, chartFileName);

                                // Configure image export options (default PNG)
                                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions();

                                // Export the chart to PNG
                                chart.ToImage(chartOutputPath, imgOptions);

                                Console.WriteLine($"  Exported chart (#{chartCounter}) from sheet \"{sheet.Name}\" to: {chartFileName}");
                            }
                            catch (Exception exChart)
                            {
                                Console.WriteLine($"  Error exporting chart (#{chartCounter}) from sheet \"{sheet.Name}\": {exChart.Message}");
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    // Continue with next file
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        // Replaces invalid filename characters with underscores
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
