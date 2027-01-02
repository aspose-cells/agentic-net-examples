using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace PreserveChartDataLabels
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PNG file
            const string outputPng = "ChartWithDataLabels.png";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["A5"].PutValue("Grape");
                sheet.Cells["B5"].PutValue(60);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data range for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // 5. Enable data labels for each series point
                foreach (Series series in chart.NSeries)
                {
                    // Show the value of each point
                    series.DataLabels.ShowValue = true;

                    // Also show the category name next to each value
                    series.DataLabels.ShowCategoryName = true;
                }

                // 6. Prepare image options – PNG with a reasonable resolution
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = true
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPng));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 7. Convert the chart to a PNG image using the overload that accepts ImageOrPrintOptions
                chart.ToImage(outputPng, imgOptions);

                Console.WriteLine($"Chart image saved successfully to '{Path.GetFullPath(outputPng)}'.");
                Console.WriteLine("Data labels (value and category) are visible in the PNG.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart image:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}