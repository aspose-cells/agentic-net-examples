using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Path for the output PNG image
        const string outputImagePath = "ChartWithChineseTitle.png";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Populate sample data for the chart
            cells["A1"].PutValue("月份");          // "Month" in Chinese
            cells["A2"].PutValue("一月");          // "January"
            cells["A3"].PutValue("二月");          // "February"
            cells["A4"].PutValue("三月");          // "March"

            cells["B1"].PutValue("销售额");        // "Sales" in Chinese
            cells["B2"].PutValue(1200);
            cells["B3"].PutValue(1500);
            cells["B4"].PutValue(1800);

            // 3. Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // 4. Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // 5. Set a Chinese title for the chart
            const string chineseTitle = "2023 年 销售额统计"; // "2023 Sales Statistics"
            chart.Title.Text = chineseTitle;
            chart.Title.Font.IsBold = true;
            chart.Title.Font.Size = 14;
            chart.Title.Font.Color = Color.DarkBlue;

            // 6. Export the chart to a PNG image file with custom options
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,
                HorizontalResolution = 300,
                VerticalResolution = 300,
                OnePagePerSheet = true
            };
            chart.ToImage(outputImagePath, imgOptions);

            // 7. Verify that the PNG file was created and has content
            if (!File.Exists(outputImagePath))
                throw new FileNotFoundException("The chart image file was not created.", outputImagePath);

            FileInfo fi = new FileInfo(outputImagePath);
            if (fi.Length == 0)
                throw new InvalidDataException("The chart image file is empty.");

            // 8. Basic verification output
            Console.WriteLine($"Chart image successfully created: {outputImagePath}");
            Console.WriteLine($"Image size: {fi.Length} bytes");
            Console.WriteLine($"Chart title set to Chinese text: \"{chineseTitle}\"");
            Console.WriteLine("Manual verification: open the PNG file and confirm that the title appears in Chinese characters.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while generating or verifying the chart image:");
            Console.Error.WriteLine(ex.Message);
            Environment.Exit(1);
        }

        Environment.Exit(0);
    }
}