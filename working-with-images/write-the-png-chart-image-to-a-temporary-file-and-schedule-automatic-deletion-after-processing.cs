using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartToTempPng
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the temporary PNG file (unique name, .png extension)
            string tempPngPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".png");

            // Ensure the temporary file is removed even if an exception occurs
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["A4"].PutValue("Banana");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(800);
                sheet.Cells["B4"].PutValue(1500);

                // ------------------------------------------------------------
                // 2. Add a column chart that uses the sample data
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories
                chart.Title.Text = "Fruit Sales";

                // ------------------------------------------------------------
                // 3. Render the chart to a PNG file in the temporary location
                // ------------------------------------------------------------
                // The overload that takes a file name and ImageType writes the image directly.
                chart.ToImage(tempPngPath, ImageType.Png);

                // ------------------------------------------------------------
                // 4. Use the generated PNG (demo: display file info)
                // ------------------------------------------------------------
                FileInfo info = new FileInfo(tempPngPath);
                Console.WriteLine($"Chart image successfully written to temporary file:");
                Console.WriteLine($"  Path : {tempPngPath}");
                Console.WriteLine($"  Size : {info.Length} bytes");

                // Here you could load the image, send it over a network, etc.
                // For demonstration we simply read the bytes.
                byte[] imageBytes = File.ReadAllBytes(tempPngPath);
                Console.WriteLine($"Read {imageBytes.Length} bytes from the temporary PNG.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during chart rendering: {ex.Message}");
            }
            finally
            {
                // ------------------------------------------------------------
                // 5. Schedule automatic deletion of the temporary file
                // ------------------------------------------------------------
                try
                {
                    if (File.Exists(tempPngPath))
                    {
                        File.Delete(tempPngPath);
                        Console.WriteLine($"Temporary file deleted: {tempPngPath}");
                    }
                }
                catch (Exception delEx)
                {
                    // If deletion fails, log but do not crash the program.
                    Console.Error.WriteLine($"Failed to delete temporary file: {delEx.Message}");
                }
            }
        }
    }
}