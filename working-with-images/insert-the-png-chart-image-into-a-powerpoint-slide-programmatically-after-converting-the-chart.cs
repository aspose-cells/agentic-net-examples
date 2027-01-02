using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Saving;

namespace InsertChartIntoPowerPoint
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string workbookPath = "ChartWorkbook.xlsx";
            string chartImagePath = "ChartImage.png";
            string presentationPath = "ChartPresentation.pptx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with sample data and a chart
                // ------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Sample data
                cells["A1"].PutValue("Category");
                cells["A2"].PutValue("Apple");
                cells["A3"].PutValue("Orange");
                cells["A4"].PutValue("Banana");

                cells["B1"].PutValue("Sales");
                cells["B2"].PutValue(1200);
                cells["B3"].PutValue(800);
                cells["B4"].PutValue(1500);

                // Add a column chart
                int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = ws.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Fruit Sales";

                // Ensure any existing workbook file is removed before saving
                if (File.Exists(workbookPath))
                {
                    File.Delete(workbookPath);
                }

                // Save the workbook (optional – useful for debugging)
                wb.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");

                // ------------------------------------------------------------
                // 2. Convert the chart to a PNG image (saved to file)
                // ------------------------------------------------------------
                if (File.Exists(chartImagePath))
                {
                    File.Delete(chartImagePath);
                }

                chart.ToImage(chartImagePath, ImageType.Png);
                Console.WriteLine($"Chart image saved to '{chartImagePath}'.");

                // ------------------------------------------------------------
                // 3. Export the workbook (including the chart) to a PowerPoint file
                // ------------------------------------------------------------
                // Aspose.Cells can directly save a workbook as PPTX.
                // The chart will appear on the slide automatically.
                PptxSaveOptions pptxOptions = new PptxSaveOptions
                {
                    OnePagePerSheet = true // each worksheet becomes a slide
                };

                if (File.Exists(presentationPath))
                {
                    File.Delete(presentationPath);
                }

                wb.Save(presentationPath, pptxOptions);
                Console.WriteLine($"Presentation saved to '{presentationPath}'.");
            }
            catch (Exception ex)
            {
                // Output full error details for debugging
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}