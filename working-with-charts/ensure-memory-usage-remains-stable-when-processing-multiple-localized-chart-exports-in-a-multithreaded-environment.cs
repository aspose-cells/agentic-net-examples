// Title: Export Excel charts to PNG for multiple locales in parallel while keeping memory usage low with Aspose.Cells for .NET
// Common Searches: how to export charts from many Excel workbooks to PNG in parallel using Aspose.Cells C# | C# Aspose.Cells process localized chart images without high memory consumption | parallel processing of Excel files with region‑specific chart export Aspose.Cells | export chart images per locale by setting workbook.Settings.Region in Aspose.Cells | stable memory usage when exporting charts from multiple workbooks concurrently
// Tags: parallel chart export Aspose.Cells | locale specific workbook region Aspose.Cells | memory efficient Excel processing C# | chart.Calculate with ChartCalculateOptions | chart image export to PNG Aspose.Cells | safe file name generation C#

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace LocalizedChartExport
{
    // The sample scans a folder for .xlsx files and uses Parallel.ForEach to process each workbook concurrently. For every requested locale it creates a Workbook, sets workbook.Settings.Region, iterates all worksheets and charts, updates chart data via ChartCalculateOptions, builds a file‑system‑safe PNG filename that includes workbook, locale, sheet and chart identifiers, exports the chart with chart.ToImage, and forces garbage collection after each locale to keep memory usage stable.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: LocalizedChartExport <inputFolder> <outputFolder> <locales>");
                Console.WriteLine("Example: LocalizedChartExport C:\\Input C:\\Output USA,UK,Japan");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];
            string[] locales = args[2].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            Directory.CreateDirectory(outputFolder);

            string[] excelFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (excelFiles.Length == 0)
            {
                Console.WriteLine("No .xlsx files found in the input folder.");
                return;
            }

            Console.WriteLine($"Found {excelFiles.Length} workbook(s). Starting processing...");

            ParallelOptions parallelOptions = new ParallelOptions
            {
                MaxDegreeOfParallelism = Environment.ProcessorCount
            };

            Parallel.ForEach(excelFiles, parallelOptions, workbookPath =>
            {
                try
                {
                    ProcessWorkbook(workbookPath, outputFolder, locales);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"ERROR processing '{Path.GetFileName(workbookPath)}': {ex.Message}");
                }
            });

            Console.WriteLine("Processing completed.");
        }

        private static void ProcessWorkbook(string workbookPath, string outputFolder, string[] locales)
        {
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Workbook file not found: {workbookPath}");
                return;
            }

            foreach (string locale in locales)
            {
                try
                {
                    using (Workbook workbook = new Workbook(workbookPath))
                    {
                        // Set workbook region based on locale
                        if (Enum.TryParse<CountryCode>(locale, true, out CountryCode country))
                        {
                            workbook.Settings.Region = country;
                        }
                        else
                        {
                            Console.WriteLine($"Warning: Locale '{locale}' not recognized. Using USA as default.");
                            workbook.Settings.Region = CountryCode.USA;
                        }

                        // Iterate through worksheets and charts
                        foreach (Worksheet sheet in workbook.Worksheets)
                        {
                            foreach (Chart chart in sheet.Charts)
                            {
                                // Ensure chart data points are up‑to‑date
                                ChartCalculateOptions calcOptions = new ChartCalculateOptions
                                {
                                    UpdateAllPoints = true
                                };
                                chart.Calculate(calcOptions);

                                // Build safe file name components
                                string safeSheetName = MakeFileSystemSafe(sheet.Name);
                                string chartIdentifier = chart.Name ??
                                                         chart.Title?.Text ??
                                                         $"Chart{chart.GetHashCode()}";
                                string safeChartName = MakeFileSystemSafe(chartIdentifier);

                                string fileName = $"{Path.GetFileNameWithoutExtension(workbookPath)}_{locale}_{safeSheetName}_{safeChartName}.png";
                                string outPath = Path.Combine(outputFolder, fileName);

                                // Export chart directly to PNG file
                                chart.ToImage(outPath, ImageType.Png);
                                Console.WriteLine($"Exported: {outPath}");
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"ERROR processing locale '{locale}' for workbook '{Path.GetFileName(workbookPath)}': {ex.Message}");
                }

                // Release memory after each locale
                GC.Collect();
                GC.WaitForPendingFinalizers();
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
