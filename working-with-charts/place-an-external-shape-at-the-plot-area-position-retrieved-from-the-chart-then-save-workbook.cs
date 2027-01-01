using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and add sample data for the chart
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Value");

            // Data
            cells["A2"].PutValue("A");
            cells["B2"].PutValue(10);
            cells["A3"].PutValue("B");
            cells["B3"].PutValue(20);
            cells["A4"].PutValue("C");
            cells["B4"].PutValue(30);

            // -----------------------------------------------------------------
            // 2. Add a column chart that uses the data
            // -----------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // -----------------------------------------------------------------
            // 3. Retrieve the plot area position and size from the chart
            // -----------------------------------------------------------------
            PlotArea plotArea = chart.PlotArea;

            // PlotArea coordinates are expressed in points (1/72 inch).
            double plotX = plotArea.X;
            double plotY = plotArea.Y;
            double plotWidth = plotArea.Width;
            double plotHeight = plotArea.Height;

            Console.WriteLine($"PlotArea Position - X:{plotX}, Y:{plotY}, Width:{plotWidth}, Height:{plotHeight}");

            // -----------------------------------------------------------------
            // 4. Create a temporary PNG image (1x1 transparent pixel)
            // -----------------------------------------------------------------
            string tempImagePath = Path.Combine(Path.GetTempPath(), "tempShapeImage.png");
            byte[] pngBytes = new byte[]
            {
                137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82,
                0,0,0,1,0,0,0,1,8,6,0,0,0,31,21,196,137,
                0,0,0,12,73,68,65,84,8,153,99,0,1,0,0,5,0,1,
                13,10,2,0,0,0,0,73,69,78,68,174,66,96,130
            };

            try
            {
                File.WriteAllBytes(tempImagePath, pngBytes);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write temporary image file: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Add the picture shape to the worksheet and position it over the plot area
            // -----------------------------------------------------------------
            Shape pictureShape = null;

            if (File.Exists(tempImagePath))
            {
                try
                {
                    using (FileStream fs = new FileStream(tempImagePath, FileMode.Open, FileAccess.Read))
                    {
                        // AddPicture overload that accepts a Stream
                        pictureShape = sheet.Shapes.AddPicture(0, 0, 0, 0, fs);
                    }

                    if (pictureShape != null)
                    {
                        // Set the exact position and size to match the plot area
                        pictureShape.X = (int)plotX;
                        pictureShape.Y = (int)plotY;
                        pictureShape.Width = (int)plotWidth;
                        pictureShape.Height = (int)plotHeight;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error adding picture shape: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("Temporary image file not found.");
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook
            // -----------------------------------------------------------------
            string outputPath = "ChartWithExternalShape.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 7. Clean up temporary image file
            // -----------------------------------------------------------------
            try
            {
                if (File.Exists(tempImagePath))
                {
                    File.Delete(tempImagePath);
                }
            }
            catch
            {
                // If deletion fails, ignore – the OS will clean up temp files eventually.
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}