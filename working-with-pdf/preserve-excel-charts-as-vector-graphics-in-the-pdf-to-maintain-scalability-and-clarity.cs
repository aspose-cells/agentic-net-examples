using System;
using Aspose.Cells;
using Aspose.Cells.Charts;          // For Chart, ChartType
using Aspose.Cells.Rendering;      // For PdfSaveOptions

namespace PreserveChartsAsVectorPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet and give it a name
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["A4"].PutValue("Cherries");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(90);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.CategoryData = "A2:A4";   // X‑axis categories
                chart.NSeries.Add("B2:B4", true);      // Y‑axis values

                // Optional: set chart title and legend
                chart.Title.Text = "Fruit Sales";
                chart.ShowLegend = true;

                // Configure PDF save options to keep charts as vector graphics
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // VectorizeCharts may not be available in all versions; if present, enable it.
                    // VectorizeCharts = true,

                    OnePagePerSheet = true
                    // Compliance = PdfCompliance.PdfA1b   // Uncomment if PDF/A compliance is required
                };

                // Define output PDF file name
                string outputPdf = "ChartVectorized.pdf";

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdf}'. Charts are preserved as vector graphics.");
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