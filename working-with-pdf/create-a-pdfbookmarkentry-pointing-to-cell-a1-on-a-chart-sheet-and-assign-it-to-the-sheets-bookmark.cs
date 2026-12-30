using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace PdfBookmarkOnChartSheet
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();

                // 2. Add a regular worksheet that will hold data for the chart.
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("A");
                dataSheet.Cells["B2"].PutValue(10);
                dataSheet.Cells["A3"].PutValue("B");
                dataSheet.Cells["B3"].PutValue(20);
                dataSheet.Cells["A4"].PutValue("C");
                dataSheet.Cells["B4"].PutValue(30);

                // 3. Add a worksheet that will act as a chart sheet (contains only a chart).
                Worksheet chartSheet = workbook.Worksheets.Add("MyChartSheet");

                // 4. Add a chart to the chart sheet using the data from the data worksheet.
                int chartIndex = chartSheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = chartSheet.Charts[chartIndex];
                chart.SetChartDataRange("Data!A1:B4", true);
                chart.Title.Text = "Sample Column Chart";

                // 5. Put a visible marker in cell A1 of the chart sheet – the bookmark destination.
                chartSheet.Cells["A1"].PutValue("Start of Chart Sheet");

                // 6. Create a PdfBookmarkEntry that points to cell A1 on the chart sheet.
                PdfBookmarkEntry bookmarkEntry = new PdfBookmarkEntry
                {
                    Text = "Chart Sheet Start",          // Title shown in PDF bookmarks pane
                    Destination = chartSheet.Cells["A1"], // Destination cell
                    IsOpen = true                         // Expanded when the PDF is opened
                };

                // 7. Assign the bookmark entry to the PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = bookmarkEntry // Embed the bookmark in the PDF
                };

                // 8. Save the workbook as PDF.
                string outputPath = "ChartSheetWithBookmark.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF file '{outputPath}' created successfully with a bookmark pointing to cell A1 on the chart sheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}