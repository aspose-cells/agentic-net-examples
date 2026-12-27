using System;
using System.IO;
using Aspose.Cells;

namespace PageSetupScalingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (if it does not exist we will create a new one)
            string inputPath = "input.xlsx";
            string outputPath = "output_scaled.xlsx";

            Workbook workbook;

            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a new workbook with sample data
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleData";

                // Populate some cells so the sheet is not empty
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Quantity");
                for (int i = 2; i <= 11; i++)
                {
                    ws.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    ws.Cells[$"B{i}"].PutValue(i * 10);
                }

                // Save the newly created workbook for reference
                workbook.Save(inputPath);
                Console.WriteLine($"Created sample workbook and saved as \"{inputPath}\".");
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the PageSetup object
            PageSetup pageSetup = worksheet.PageSetup;

            // PaperWidth and PaperHeight are returned in points (1 point = 1/72 inch)
            double paperWidthPoints = pageSetup.PaperWidth;
            double paperHeightPoints = pageSetup.PaperHeight;

            Console.WriteLine($"Current paper size (points): Width = {paperWidthPoints}, Height = {paperHeightPoints}");

            // Desired printable area in points (example: 800 x 600 points)
            double targetWidthPoints = 800.0;
            double targetHeightPoints = 600.0;

            // Calculate scaling factors for width and height
            double scaleX = targetWidthPoints / paperWidthPoints;
            double scaleY = targetHeightPoints / paperHeightPoints;

            // Use the smaller factor to keep the aspect ratio intact
            double finalScale = Math.Min(scaleX, scaleY);

            // Aspose.Cells expects Zoom as an integer percentage (e.g., 100 = 100%)
            int zoomPercent = (int)Math.Round(finalScale * 100);

            // Ensure zoom is within the allowed range (10% - 400%)
            zoomPercent = Math.Max(10, Math.Min(zoomPercent, 400));

            // Apply the calculated zoom to the page setup
            pageSetup.Zoom = zoomPercent;

            Console.WriteLine($"Calculated scaling factor: {finalScale:F4}");
            Console.WriteLine($"Applied Zoom percentage: {zoomPercent}%");

            // Save the workbook with the new scaling applied
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved with custom scaling as \"{outputPath}\".");
        }
    }
}