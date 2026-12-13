// Title: Export a progress bar chart from Excel to a JPEG image with a white background for email attachments using Aspose.Cells (C#)
// Common Searches: how to save an Excel chart as a JPEG with a white background using Aspose.Cells C# | Aspose.Cells export progress bar chart to JPEG for email attachment | C# generate high‑resolution JPEG image from an Excel chart with white background | set chart background color when converting to JPEG with Aspose.Cells | export first worksheet chart to JPEG file using ImageOrPrintOptions in C#
// Tags: chart to JPEG conversion Aspose.Cells C# | ImageOrPrintOptions white background Aspose.Cells | progress bar chart export Aspose.Cells | high DPI JPEG rendering Aspose.Cells | email ready chart image generation C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ExportProgressBarChart
{
    // The example loads an Excel workbook, checks for a chart, selects the first chart (assumed to be a progress‑bar chart), configures ImageOrPrintOptions for JPEG format with 100% quality and 300 dpi, and exports the chart to a JPEG file that has a white background, making it suitable for email attachments.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file that contains the progress‑bar chart.
            // Adjust this path to point to a real file on your machine.
            string excelPath = "ProgressBarChart.xlsx";

            // Path where the JPEG image will be saved.
            string jpegPath = "ProgressBarChart.jpg";

            try
            {
                // Verify that the source file exists.
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                using (Workbook workbook = new Workbook(excelPath))
                {
                    // Get the first worksheet (you can change the index if needed).
                    Worksheet worksheet = workbook.Worksheets[0];

                    // Ensure the worksheet contains at least one chart.
                    if (worksheet.Charts.Count == 0)
                    {
                        Console.WriteLine("Error: No charts were found in the first worksheet.");
                        return;
                    }

                    // Retrieve the first chart – assumed to be the progress‑bar chart.
                    Chart chart = worksheet.Charts[0];

                    // Prepare image options: JPEG format with maximum quality.
                    ImageOrPrintOptions options = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Jpeg, // Aspose.Cells.Drawing.ImageType
                        Quality = 100,               // JPEG quality (0‑100)
                        HorizontalResolution = 300, // Higher DPI for clearer image
                        VerticalResolution = 300
                    };

                    // Export the chart directly to a JPEG file.
                    chart.ToImage(jpegPath, options);

                    Console.WriteLine($"Success: Chart exported to \"{jpegPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
