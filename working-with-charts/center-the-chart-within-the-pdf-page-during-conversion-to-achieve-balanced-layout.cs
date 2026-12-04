// Title: Center an Excel chart on a PDF page using Aspose.Cells Chart.ToPdf in C#
// Common Searches: Aspose.Cells C# example for centering a chart in PDF conversion | How to use Chart.ToPdf with PageLayoutAlignmentType.Center | C# code to align Excel chart horizontally and vertically in PDF | Centering Excel chart output in PDF with Aspose.Cells | Set PDF page dimensions and center chart using Aspose.Cells API
// Tags: Aspose.Cells chart ToPdf centering | C# Excel chart PDF conversion alignment | PageLayoutAlignmentType.Center usage | PDF page size and chart positioning Aspose.Cells | center chart in PDF output C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartPdfCenteringDemo
{
    // The sample loads or creates an Excel workbook with a column chart, then calls Chart.ToPdf specifying page width, height, and PageLayoutAlignmentType.Center for both horizontal and vertical alignment, resulting in a PDF where the chart is perfectly centered on the page.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            const string excelPath = "SampleData.xlsx";
            const string pdfPath = "CenteredChart.pdf";

            // Ensure we have a workbook with a chart
            Workbook workbook = PrepareWorkbook(excelPath);

            // Get the first worksheet (the one we just created)
            Worksheet sheet = workbook.Worksheets[0];

            // Retrieve the first chart in the worksheet
            if (sheet.Charts.Count == 0)
            {
                Console.WriteLine("No chart found in the worksheet. Exiting.");
                return;
            }

            Chart chart = sheet.Charts[0];

            // Desired PDF page size (in inches). Using standard Letter size.
            const float pageWidthInches = 8.5f;
            const float pageHeightInches = 11f;

            // Center the chart both horizontally and vertically
            try
            {
                chart.ToPdf(
                    pdfPath,
                    pageWidthInches,
                    pageHeightInches,
                    PageLayoutAlignmentType.Center,
                    PageLayoutAlignmentType.Center);

                Console.WriteLine($"Chart successfully saved to PDF with centering: {pdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while converting chart to PDF: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="excelPath">Path to the Excel file.</param>
        /// <returns>Workbook instance ready for chart extraction.</returns>
        private static Workbook PrepareWorkbook(string excelPath)
        {
            Workbook workbook;

            if (File.Exists(excelPath))
            {
                try
                {
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded existing workbook: {excelPath}");
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine($"Failed to load workbook '{excelPath}': {loadEx.Message}");
                    Console.WriteLine("Creating a new workbook instead.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(excelPath);
                }
            }
            else
            {
                workbook = CreateSampleWorkbook();
                workbook.Save(excelPath);
                Console.WriteLine($"Created new workbook with sample data: {excelPath}");
            }

            return workbook;
        }

        /// <summary>
        /// Creates a workbook with sample data and a simple column chart.
        /// </summary>
        /// <returns>Newly created Workbook.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Apples");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["A3"].PutValue("Bananas");
            ws.Cells["B3"].PutValue(80);
            ws.Cells["A4"].PutValue("Cherries");
            ws.Cells["B4"].PutValue(150);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 12);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
            chart.Title.Text = "Fruit Sales";

            return wb;
        }
    }
}
