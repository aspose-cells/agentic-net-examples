// Title: Export a chart to JPEG with Aspose.Cells in C# and verify the file size is within a specific byte range
// Common Searches: Aspose.Cells C# export chart as JPEG and check file size limits | How to set JPEG quality and DPI when exporting a chart with Aspose.Cells | Validate exported JPEG image size range in a .NET application using Aspose.Cells | C# code to ensure chart JPEG output is between 50KB and 500KB with Aspose.Cells | Aspose.Cells ImageOrPrintOptions example for JPEG quality validation
// Tags: Aspose.Cells chart to JPEG export | ImageOrPrintOptions JPEG quality setting | Chart export DPI configuration Aspose.Cells | Validate JPEG file size C# | File size range verification .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsJpegValidation
{
    // The sample creates a workbook, adds a column chart, and uses Aspose.Cells ImageOrPrintOptions to export the chart as a JPEG with quality 80 and 300 DPI. After export, it reads the JPEG file size and confirms that it falls between the defined minimum (50 KB) and maximum (500 KB) byte thresholds.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the JPEG image will be saved
            const string outputImagePath = "ExportedChart.jpg";

            // Expected file size range in bytes (example: 50 KB to 500 KB)
            const long minFileSize = 50 * 1024;   // 50 KB
            const long maxFileSize = 500 * 1024;  // 500 KB

            try
            {
                // 1. Create a workbook and populate it with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(800);
                sheet.Cells["B4"].PutValue(1500);

                // 2. Add a column chart based on the data
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.SetChartDataRange("A1:B4", true);

                // 3. Configure image export options for JPEG
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,
                    Quality = 80,                     // JPEG quality (0‑100)
                    HorizontalResolution = 300,       // DPI
                    VerticalResolution = 300,
                    Transparent = false
                };

                // 4. Export the chart to a JPEG file using the options
                chart.ToImage(outputImagePath, imgOptions);
                Console.WriteLine($"Chart exported to JPEG: {outputImagePath}");

                // 5. Validate the file size falls within the acceptable range
                bool isValid = ValidateJpegFileSize(outputImagePath, minFileSize, maxFileSize, out long actualSize);
                if (isValid)
                {
                    Console.WriteLine($"SUCCESS: JPEG file size {actualSize} bytes is within the expected range ({minFileSize}-{maxFileSize} bytes).");
                }
                else
                {
                    Console.WriteLine($"FAILURE: JPEG file size {actualSize} bytes is outside the expected range ({minFileSize}-{maxFileSize} bytes).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"ERROR: An exception occurred - {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path to the JPEG file.</param>
        /// <param name="minBytes">Minimum acceptable file size in bytes.</param>
        /// <param name="maxBytes">Maximum acceptable file size in bytes.</param>
        /// <param name="actualSize">Outputs the actual file size (0 if file does not exist).</param>
        /// <returns>True if the file exists and its size is within the range; otherwise false.</returns>
        private static bool ValidateJpegFileSize(string filePath, long minBytes, long maxBytes, out long actualSize)
        {
            actualSize = 0;

            if (string.IsNullOrWhiteSpace(filePath))
                return false;

            if (!File.Exists(filePath))
                return false;

            FileInfo info = new FileInfo(filePath);
            actualSize = info.Length;

            return actualSize >= minBytes && actualSize <= maxBytes;
        }
    }
}
