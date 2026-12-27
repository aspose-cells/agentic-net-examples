using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ChartTitleJapaneseVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output JPEG image
            string outputImagePath = "ChartWithJapaneseTitle.jpg";

            // Variables that need to be accessed after chart creation
            Chart chart = null;
            string japaneseTitle = null;

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(1500);
                sheet.Cells["B4"].PutValue(1800);

                // 3. Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Set the chart title to Japanese characters
                japaneseTitle = "売上高"; // Means "Sales"
                chart.Title.Text = japaneseTitle;
                chart.Title.IsVisible = true;

                // 6. Prepare image export options (JPEG with high quality)
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Jpeg,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Quality = 95
                };

                // 7. Export the chart to a JPEG file
                chart.ToImage(outputImagePath, imgOptions);
                Console.WriteLine($"Chart exported successfully to '{outputImagePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during chart creation or export: {ex.Message}");
                return;
            }

            // 8. Verify that the JPEG file exists and has a reasonable size
            if (!File.Exists(outputImagePath))
            {
                Console.WriteLine("Verification failed: JPEG file was not created.");
                return;
            }

            FileInfo fi = new FileInfo(outputImagePath);
            if (fi.Length == 0)
            {
                Console.WriteLine("Verification failed: JPEG file is empty.");
                return;
            }

            Console.WriteLine($"JPEG file size: {fi.Length} bytes.");

            // 9. Final logical verification: confirm that the chart object's title text is the expected Japanese string
            if (chart != null && chart.Title.Text == japaneseTitle)
            {
                Console.WriteLine("Chart title text matches the expected Japanese characters.");
                Console.WriteLine("Verification completed: The chart title should appear in the exported JPEG image.");
            }
            else
            {
                Console.WriteLine("Verification failed: Chart title text does not match the expected value.");
            }
        }
    }
}