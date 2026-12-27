using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportChartAsPng
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook file – replace with your actual file path if needed
            const string inputWorkbookPath = "SampleChart.xlsx";

            // Output files – will be created in the same folder as the executable
            const string outputWorkbookPath = "SampleChart_Output.xlsx";
            const string chartImagePath = "SampleChart.png";

            try
            {
                // Verify that the input workbook exists
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.WriteLine($"Input file \"{inputWorkbookPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Access the first worksheet (you can change the index or name as required)
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that the worksheet contains at least one chart
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts were found in the first worksheet.");
                    return;
                }

                // Get the first chart in the worksheet
                Chart chart = worksheet.Charts[0];

                // Configure image export options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    // Set the desired DPI (dots per inch)
                    HorizontalResolution = 300,
                    VerticalResolution = 300,

                    // Ensure the whole chart fits on a single page
                    OnePagePerSheet = true
                };

                // Export the chart to a PNG file with the specified DPI
                try
                {
                    chart.ToImage(chartImagePath, imgOptions);
                    Console.WriteLine($"Chart successfully exported to \"{chartImagePath}\" at 300 DPI.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to export chart:");
                    Console.WriteLine(ex.Message);
                }

                // Save the workbook alongside the image (unchanged content)
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved as \"{outputWorkbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}