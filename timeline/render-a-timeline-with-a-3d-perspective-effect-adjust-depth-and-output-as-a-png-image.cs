using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // For ImageType enum

namespace Timeline3DPerspectiveDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output image
            const string outputImagePath = "timeline_3d.png";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data: dates and corresponding values
                sheet.Cells[0, 0].PutValue("Date");
                sheet.Cells[0, 1].PutValue("Value");

                DateTime startDate = new DateTime(2023, 1, 1);
                Random rnd = new Random();
                for (int i = 1; i <= 10; i++)
                {
                    sheet.Cells[i, 0].PutValue(startDate.AddDays(i * 30)); // monthly intervals
                    sheet.Cells[i, 1].PutValue(rnd.Next(50, 200));
                }

                // Add a 3‑D column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column3D, 12, 0, 28, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set chart title
                chart.Title.Text = "3‑D Timeline Demo";

                // Set the data range for the chart (including headers)
                chart.NSeries.Add("B2:B11", true);
                chart.NSeries.CategoryData = "A2:A11";

                // Enable 3‑D view and adjust perspective
                chart.Perspective = 30;   // Perspective angle (0‑90)

                // Optional: apply a predefined style
                chart.Style = 2;

                // Configure image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Transparent = false
                };

                // Render the chart to a PNG file
                chart.ToImage(outputImagePath, imgOptions);
                Console.WriteLine($"Timeline chart rendered successfully to \"{outputImagePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while creating or rendering the chart: " + ex.Message);
            }
        }
    }
}