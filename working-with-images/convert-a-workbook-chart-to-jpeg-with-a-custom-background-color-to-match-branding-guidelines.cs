using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // For ImageType enum

namespace ChartToJpegWithBranding
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output paths (adjust as needed)
            string inputFile = "InputWorkbook.xlsx";
            string outputImage = "ChartBranding.jpeg";

            // Verify input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Assume we want the first worksheet; modify if needed
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart
                if (sheet.Charts.Count == 0)
                {
                    Console.WriteLine("Error: No charts found in the first worksheet.");
                    return;
                }

                // Get the first chart (you can change the index to target a specific chart)
                Chart chart = sheet.Charts[0];

                // ------------------------------------------------------------
                // Apply branding: set a custom background color for the chart.
                // We'll change the Chart Area background (the area surrounding the plot).
                // ------------------------------------------------------------
                Color brandingColor = Color.FromArgb(30, 144, 255); // Example: DodgerBlue

                // Set background color for Chart Area
                chart.ChartArea.Area.ForegroundColor = brandingColor;

                // Set background color for Plot Area (optional)
                chart.PlotArea.Area.ForegroundColor = brandingColor;

                // ------------------------------------------------------------
                // Prepare image options: JPEG format with custom quality and resolution.
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,
                    Quality = 90,                     // JPEG quality (0-100)
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Transparent = false                // JPEG does not support transparency
                };

                // Convert the chart to JPEG and save to file
                chart.ToImage(outputImage, imgOptions);

                Console.WriteLine($"Chart successfully exported to \"{outputImage}\" with branding background.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}