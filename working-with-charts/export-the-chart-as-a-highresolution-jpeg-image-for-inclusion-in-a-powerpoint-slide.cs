using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace ExportChartToHighResJpeg
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source Excel file and the output JPEG image
            string excelPath = "ChartData.xlsx";
            string jpegPath = "ChartHighRes.jpg";

            try
            {
                // Ensure the source workbook exists; if not, create a sample workbook with a chart
                if (!File.Exists(excelPath))
                {
                    CreateSampleWorkbookWithChart(excelPath);
                    Console.WriteLine($"Sample workbook created at '{excelPath}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that the worksheet contains at least one chart
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the worksheet. Exiting.");
                    return;
                }

                // Get the first chart (you can adjust the index as needed)
                Chart chart = worksheet.Charts[0];

                // Configure high‑resolution image options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,          // JPEG format
                    HorizontalResolution = 300,          // 300 DPI horizontal
                    VerticalResolution = 300,            // 300 DPI vertical
                    Quality = 90                         // JPEG quality (0‑100)
                };

                // Export the chart to a high‑resolution JPEG file
                chart.ToImage(jpegPath, options);
                Console.WriteLine($"Chart successfully exported to high‑resolution JPEG at '{jpegPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data and a column chart.
        /// This method is used only when the expected source Excel file does not exist.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithChart(string filePath)
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["A2"].PutValue("Q1");
            ws.Cells["A3"].PutValue("Q2");
            ws.Cells["A4"].PutValue("Q3");
            ws.Cells["A5"].PutValue("Q4");

            ws.Cells["B1"].PutValue("Sales");
            ws.Cells["B2"].PutValue(15000);
            ws.Cells["B3"].PutValue(20000);
            ws.Cells["B4"].PutValue(18000);
            ws.Cells["B5"].PutValue(22000);

            // Add a column chart covering the data range
            int chartIndex = ws.Charts.Add(ChartType.Column, 7, 0, 20, 10);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";
            chart.Title.Text = "Quarterly Sales";

            // Save the workbook
            wb.Save(filePath);
        }
    }
}