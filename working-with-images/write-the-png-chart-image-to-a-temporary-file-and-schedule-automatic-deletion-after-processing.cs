using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // For ImageType enum

namespace AsposeCellsChartToTempPng
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (adjust as needed)
            const string sourceExcelPath = "SampleChart.xlsx";

            // Verify source file exists
            if (!File.Exists(sourceExcelPath))
            {
                Console.WriteLine($"Source file not found: {sourceExcelPath}");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(sourceExcelPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Ensure there is at least one chart in the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            if (sheet.Charts.Count == 0)
            {
                Console.WriteLine("No charts found in the first worksheet.");
                workbook.Dispose();
                return;
            }

            // Get the first chart
            Chart chart = sheet.Charts[0];

            // Create a temporary file name with .png extension
            string tempFilePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".png");

            // Render the chart to the temporary PNG file
            try
            {
                // Use Chart.ToImage with ImageType enum
                chart.ToImage(tempFilePath, ImageType.Png);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to render chart to PNG: {ex.Message}");
                workbook.Dispose();
                return;
            }

            // At this point the PNG file exists. Perform any required processing.
            try
            {
                FileInfo info = new FileInfo(tempFilePath);
                Console.WriteLine($"Chart image written to temporary file: {tempFilePath}");
                Console.WriteLine($"File size: {info.Length} bytes");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error accessing temporary file: {ex.Message}");
            }
            finally
            {
                // Schedule automatic deletion of the temporary file.
                try
                {
                    if (File.Exists(tempFilePath))
                    {
                        File.Delete(tempFilePath);
                        Console.WriteLine("Temporary file deleted successfully.");
                    }
                }
                catch (Exception delEx)
                {
                    Console.WriteLine($"Failed to delete temporary file: {delEx.Message}");
                }
            }

            // Clean up workbook resources
            try
            {
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error disposing workbook: {ex.Message}");
            }
        }
    }
}