using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Charts;

namespace AsposeCellsWatermarkExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["A3"].PutValue("B");
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["A4"].PutValue("C");
                worksheet.Cells["B4"].PutValue(30);

                // Add a column chart
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Sample Chart";

                // Retrieve chart position and size via the underlying ChartShape
                ChartShape chartShape = chart.ChartObject;
                int topRow = chartShape.UpperLeftRow;
                int top = chartShape.Top;
                int leftColumn = chartShape.UpperLeftColumn;
                int left = chartShape.Left;
                int height = chartShape.Height;
                int width = chartShape.Width;

                // Add WordArt as a watermark over the chart area
                Shape watermark = chart.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "CONFIDENTIAL",
                    topRow,
                    top,
                    leftColumn,
                    left,
                    height,
                    width);

                // Rotate the WordArt 30 degrees for a diagonal effect
                watermark.RotationAngle = 30;

                // Make the watermark semi‑transparent
                watermark.Fill.Transparency = 0.8; // 80% transparent

                // Center the text within the shape
                watermark.TextHorizontalAlignment = TextAlignmentType.Center;
                watermark.TextVerticalAlignment = TextAlignmentType.Center;

                // Save the workbook
                string outputPath = "ChartWithWatermark.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}