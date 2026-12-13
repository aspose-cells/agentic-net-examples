// Title: Export a chart sheet to PDF in landscape orientation using Aspose.Cells for .NET
// Common Searches: how to export a chart sheet as a PDF in landscape mode with Aspose.Cells C# | Aspose.Cells set chart page orientation to landscape before saving to PDF | C# convert a column chart to PDF with landscape page setup using Aspose.Cells | set PDF page orientation for a chart sheet in Aspose.Cells .NET | Aspose.Cells PdfSaveOptions landscape orientation for chart sheet
// Tags: chart sheet PDF export landscape Aspose.Cells | set chart page orientation Aspose.Cells C# | PdfSaveOptions OnePagePerSheet Aspose.Cells | column chart PDF conversion Aspose.Cells | chart page setup paper size Aspose.Cells | export chart to PDF landscape orientation .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartToPdf
{
    // The example creates a workbook with sample data, adds a column chart on a chart sheet, configures the chart's PageSetup to landscape (A4 paper size, 100% zoom), and saves the workbook as a single‑page PDF using PdfSaveOptions with OnePagePerSheet and optional PDF/A‑1b compliance.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add sample data for the chart.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data (Category vs Value)
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("A");
                dataSheet.Cells["B2"].PutValue(10);
                dataSheet.Cells["A3"].PutValue("B");
                dataSheet.Cells["B3"].PutValue(20);
                dataSheet.Cells["A4"].PutValue("C");
                dataSheet.Cells["B4"].PutValue(30);

                // -----------------------------------------------------------------
                // 2. Add a chart sheet and create a column chart.
                // -----------------------------------------------------------------
                int chartSheetIndex = workbook.Worksheets.Add(SheetType.Chart);
                Worksheet chartSheet = workbook.Worksheets[chartSheetIndex];
                chartSheet.Name = "Chart";

                // Add a column chart that occupies the whole sheet.
                int chartIndex = chartSheet.Charts.Add(ChartType.Column, 0, 0, chartSheet.Cells.MaxColumn * 64, chartSheet.Cells.MaxRow * 20);
                Chart chart = chartSheet.Charts[chartIndex];

                // Set the data range for the chart.
                chart.SetChartDataRange("A1:B4", true);

                // -----------------------------------------------------------------
                // 3. Set the chart's page orientation to Landscape.
                // -----------------------------------------------------------------
                chart.PageSetup.Orientation = PageOrientationType.Landscape;

                // Optional: adjust other page setup properties if needed.
                chart.PageSetup.PaperSize = PaperSizeType.PaperA4;
                chart.PageSetup.Zoom = 100;

                // -----------------------------------------------------------------
                // 4. Save the workbook (chart sheet) as a PDF.
                // -----------------------------------------------------------------
                string outputPdfPath = Path.Combine(Environment.CurrentDirectory, "ChartLandscape.pdf");

                // Use PdfSaveOptions to ensure the whole chart fits on one page.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true, // each sheet (including chart sheet) on a single PDF page
                    Compliance = PdfCompliance.PdfA1b // optional compliance setting
                };

                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Chart successfully saved as PDF with landscape orientation: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while converting the chart to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
