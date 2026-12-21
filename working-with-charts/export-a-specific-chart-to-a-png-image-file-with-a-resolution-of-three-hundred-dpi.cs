// Title: Export the first chart from an Excel workbook to a 300 DPI PNG file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export chart to PNG with 300 DPI resolution | How to save an Excel chart as high‑resolution PNG using Aspose.Cells .NET | C# extract first chart in workbook and render it at 300 DPI | Set image resolution when converting Excel chart to PNG with Aspose.Cells | Command‑line tool for exporting Excel chart to 300 DPI PNG in .NET
// Tags: chart to PNG conversion with custom DPI Aspose.Cells | ImageOrPrintOptions DPI configuration for chart export | export first worksheet chart as high‑resolution image | Aspose.Cells C# chart rendering to PNG format | command‑line Excel chart export .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ExportChart
{
    // The sample loads an Excel workbook, finds the first chart across all worksheets, configures ImageOrPrintOptions for PNG format with 300 DPI horizontal and vertical resolution, and exports the chart to a specified PNG file path supplied via command‑line arguments, including error handling for missing files and exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input Excel file path and output PNG file path.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportChart <input.xlsx> <output.png>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Find the first chart in the workbook.
                Chart targetChart = null;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Charts.Count > 0)
                    {
                        targetChart = ws.Charts[0];
                        break;
                    }
                }

                if (targetChart == null)
                {
                    Console.WriteLine("Error: No chart found in the workbook.");
                    return;
                }

                // Configure image options: PNG format with 300 DPI resolution.
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Export the chart to the specified PNG file.
                targetChart.ToImage(outputPath, imgOptions);

                Console.WriteLine($"Chart successfully exported to \"{outputPath}\" at 300 DPI.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while exporting the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
