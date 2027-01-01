using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartZOrderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate sample data for the chart
                // -------------------------------------------------
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("Jan");
                worksheet.Cells["A3"].PutValue("Feb");
                worksheet.Cells["A4"].PutValue("Mar");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["B3"].PutValue(45);
                worksheet.Cells["B4"].PutValue(25);

                // -------------------------------------------------
                // 2. Add a column chart that uses the data above
                // -------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Retrieve the underlying shape of the chart.
                // The chart shape is stored in the worksheet's Shapes collection at the same index.
                ChartShape chartShape = worksheet.Shapes[chartIndex] as ChartShape;
                if (chartShape == null)
                {
                    throw new InvalidOperationException("Unable to obtain the chart shape.");
                }

                // -------------------------------------------------
                // 3. Create a simple picture in memory (acts as a linked picture)
                // -------------------------------------------------
                // A 1x1 pixel PNG (transparent) encoded in base64
                const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(base64Png);

                using (MemoryStream picStream = new MemoryStream(pngBytes))
                {
                    // Add the picture to the worksheet.
                    // Parameters: topRow, leftColumn, bottomRow, rightColumn, image stream
                    Picture picture = worksheet.Shapes.AddPicture(6, 1, 14, 4, picStream);

                    // -------------------------------------------------
                    // 4. Adjust Z‑order: send the chart shape backward so the picture appears on top
                    // -------------------------------------------------
                    // Negative value moves the shape toward the back.
                    chartShape.ToFrontOrBack(-1);

                    // Ensure the picture is at the front.
                    picture.ToFrontOrBack(1);
                }

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "ChartWithPictureZOrder.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}