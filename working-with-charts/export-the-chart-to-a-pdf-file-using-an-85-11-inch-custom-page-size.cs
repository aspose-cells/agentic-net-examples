// Title: Export a column chart to a PDF file with an 8.5 × 11 inch custom page size using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export chart to PDF with specific page dimensions | how to set custom page width and height when converting an Excel chart to PDF in .NET | center chart on PDF page using Aspose.Cells Chart.ToPdf method | export column chart as PDF with 8.5x11 inches page size in C# | Aspose.Cells chart PDF conversion page layout alignment example
// Tags: chart to pdf custom page size Aspose.Cells | column chart pdf export Aspose.Cells | set pdf page dimensions chart Aspose.Cells | chart alignment on pdf page Aspose.Cells | Chart.ToPdf page layout options

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ExportChartToPdf
{
    // The example creates a workbook, adds sample data, builds a column chart, and uses Chart.ToPdf to generate a PDF named ChartExport_8_5x11.pdf with an 8.5 × 11 inch page size, centering the chart horizontally and vertically.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output PDF file path
            string pdfOutputPath = "ChartExport_8_5x11.pdf";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["A4"].PutValue("Cherries");

                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["B4"].PutValue(150);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 12);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Optional: set a title for the chart
                chart.Title.Text = "Fruit Sales";

                // Export the chart to PDF with custom page size 8.5 x 11 inches,
                // centered horizontally and vertically on the page.
                chart.ToPdf(
                    pdfOutputPath,
                    8.5f,                     // desired page width in inches
                    11f,                      // desired page height in inches
                    PageLayoutAlignmentType.Center, // horizontal alignment
                    PageLayoutAlignmentType.Center  // vertical alignment
                );

                Console.WriteLine($"Chart successfully exported to PDF: {pdfOutputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the chart to PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
