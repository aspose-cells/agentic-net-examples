using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportChartToPdfTransparent
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF file
            const string outputPdfPath = "ChartTransparent.pdf";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and add sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(25);

                // -----------------------------------------------------------------
                // 2. Add a chart that uses the data above
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Make the chart plot area fully transparent
                chart.PlotArea.Area.FillFormat.Transparency = 1.0; // 100% transparent

                // -----------------------------------------------------------------
                // 3. Configure PDF save options
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render each sheet on a single page (optional, makes the PDF smaller)
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook (the chart will appear on a transparent PDF page)
                // -----------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Chart exported to PDF with transparent background: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}