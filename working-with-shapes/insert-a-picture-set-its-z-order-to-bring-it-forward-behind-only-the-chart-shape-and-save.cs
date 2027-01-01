using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsZOrderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image file that will be inserted as a picture.
            const string imagePath = "sample.jpg";

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Image file \"{imagePath}\" not found. Please place a valid image file in the working directory.");
                return;
            }

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Add a background rectangle shape (to demonstrate Z‑order).
                // ------------------------------------------------------------
                // Parameters: upperLeftRow, top, upperLeftColumn, left, height, width
                Shape backgroundRect = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
                backgroundRect.Fill.SolidFill.Color = System.Drawing.Color.LightGray;

                // ------------------------------------------------------------
                // 2. Insert a picture.
                // ------------------------------------------------------------
                Picture picture;
                using (FileStream imageStream = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
                {
                    // AddPicture overload: (topRow, leftColumn, stream, widthScale, heightScale)
                    picture = worksheet.Shapes.AddPicture(5, 1, imageStream, 100, 100);
                }

                // ------------------------------------------------------------
                // 3. Add a chart that will appear on top of the picture.
                // ------------------------------------------------------------
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 15, 0, 25, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Populate some sample data for the chart.
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);
                worksheet.Cells["A4"].PutValue(40);
                worksheet.Cells["A5"].PutValue(50);

                // Use the data range A1:A5 as the series values.
                chart.NSeries.Add("A1:A5", true);
                chart.Title.Text = "Sample Column Chart";

                // ------------------------------------------------------------
                // 4. Adjust Z‑order: bring the picture forward one level.
                //    The chart remains the topmost shape.
                // ------------------------------------------------------------
                picture.ToFrontOrBack(1); // Positive value moves the shape forward.

                // ------------------------------------------------------------
                // 5. Save the workbook.
                // ------------------------------------------------------------
                const string outputPath = "ZOrderDemoOutput.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}