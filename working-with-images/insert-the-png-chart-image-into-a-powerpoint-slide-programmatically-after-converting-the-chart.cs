using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // For ImageType enum
using Aspose.Cells.Slides;    // For PptxSaveOptions

namespace InsertChartIntoPowerPoint
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these if you place the files elsewhere
            string excelPath = "input.xlsx";
            string chartImagePath = "chart.png";
            string pptxPath = "output.pptx";

            // Validate input Excel file
            if (!File.Exists(excelPath))
            {
                Console.Error.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            try
            {
                // ---------- 1. Load workbook and locate a chart ----------
                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0];

                if (sheet.Charts.Count == 0)
                {
                    Console.Error.WriteLine("Error: No charts found in the first worksheet.");
                    return;
                }

                // Use the first chart in the worksheet
                Chart chart = sheet.Charts[0];

                // ---------- 2. Convert the chart to a PNG image ----------
                // Remove any existing image file to avoid conflicts
                if (File.Exists(chartImagePath))
                {
                    File.Delete(chartImagePath);
                }

                // Save the chart as PNG
                chart.ToImage(chartImagePath, ImageType.Png);
                Console.WriteLine($"Chart image saved to '{chartImagePath}'.");

                // ---------- 3. Create a new workbook to hold the picture ----------
                Workbook pptWorkbook = new Workbook();
                Worksheet pictureSheet = pptWorkbook.Worksheets[0];

                // Add the PNG image as a picture shape
                pictureSheet.Pictures.Add(0, 0, chartImagePath);
                Console.WriteLine("Chart image added to a worksheet as a picture.");

                // ---------- 4. Save the workbook as a PowerPoint presentation ----------
                // Each worksheet becomes one slide
                PptxSaveOptions saveOptions = new PptxSaveOptions
                {
                    OnePagePerSheet = true
                };

                pptWorkbook.Save(pptxPath, saveOptions);
                Console.WriteLine($"Presentation saved to '{pptxPath}'.");

                // Optional: clean up the temporary chart image file
                // File.Delete(chartImagePath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}