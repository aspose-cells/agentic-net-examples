// Title: Export each chart from an Excel worksheet to a JPEG file named after the worksheet using Aspose.Cells for .NET
// Common Searches: how to export charts from an Excel workbook to JPEG files with worksheet-based filenames using Aspose.Cells C# | Aspose.Cells C# save chart as JPEG and include worksheet name in file name | C# iterate worksheets and export each chart to separate JPEG image with safe file name | Aspose.Cells chart.ToImage JPEG options example for multiple worksheets | generate JPEG images for Excel charts and avoid invalid filename characters in C#
// Tags: Aspose.Cells chart image generation | ImageOrPrintOptions JPEG configuration | worksheet-based chart file naming | safe filename creation for Excel worksheet names | batch export of Excel charts using Aspose.Cells

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;          // Needed for ImageType enum
using Aspose.Cells.Rendering;

namespace ChartImageExporter
{
    // The C# program loads an Excel workbook, loops through all worksheets, and for each worksheet that contains charts it creates a file‑system‑safe name derived from the worksheet title. Each chart is saved as a JPEG image via Aspose.Cells' ImageOrPrintOptions, producing files like "WorksheetName_Chart1.jpg". Errors are logged, and the workbook is properly disposed after processing.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook.
                workbook = new Workbook(workbookPath);

                // Iterate through each worksheet.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Skip worksheets that contain no charts.
                    if (worksheet.Charts == null || worksheet.Charts.Count == 0)
                    {
                        Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains no charts. Skipping.");
                        continue;
                    }

                    // Prepare a safe base file name derived from the worksheet name.
                    string safeWorksheetName = MakeSafeFileName(worksheet.Name);

                    // Export each chart on the worksheet.
                    for (int i = 0; i < worksheet.Charts.Count; i++)
                    {
                        Chart chart = worksheet.Charts[i];
                        string outputFileName = $"{safeWorksheetName}_Chart{i + 1}.jpg";

                        try
                        {
                            // Configure image options for JPEG output.
                            ImageOrPrintOptions options = new ImageOrPrintOptions
                            {
                                ImageType = ImageType.Jpeg
                            };

                            // Save the chart image.
                            chart.ToImage(outputFileName, options);
                            Console.WriteLine($"Saved chart {i + 1} from worksheet \"{worksheet.Name}\" to \"{outputFileName}\".");
                        }
                        catch (Exception exChart)
                        {
                            Console.WriteLine($"Failed to export chart {i + 1} from worksheet \"{worksheet.Name}\": {exChart.Message}");
                        }
                    }
                }

                Console.WriteLine("All chart images have been exported successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released.
                workbook?.Dispose();
            }
        }

        private static string MakeSafeFileName(string name)
        {
            char[] invalidChars = Path.GetInvalidFileNameChars();
            return new string(name.Select(ch => invalidChars.Contains(ch) ? '_' : ch).ToArray());
        }
    }
}
