using System;
using Aspose.Cells;
using Aspose.Cells.Charts;          // Required for Chart, ChartType
using Aspose.Cells.Rendering;      // Required for PdfBookmarkEntry and PdfSaveOptions

namespace AsposeCellsPdfBookmarkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add sample data to the first sheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Access the default worksheet (index 0)
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "DataSheet";

                // Populate data that will be used for charts
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("Item 1");
                dataSheet.Cells["B2"].PutValue(120);
                dataSheet.Cells["A3"].PutValue("Item 2");
                dataSheet.Cells["B3"].PutValue(85);
                dataSheet.Cells["A4"].PutValue("Item 3");
                dataSheet.Cells["B4"].PutValue(60);

                // -----------------------------------------------------------------
                // 2. Add a regular chart to the data sheet (optional – just for demo)
                // -----------------------------------------------------------------
                int chartIndex = dataSheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = dataSheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Sample Column Chart";

                // -----------------------------------------------------------------
                // 3. Add a sheet that will act as a chart sheet.
                //    (AddChartSheet is not available in the current library version,
                //     so we create a normal worksheet and place a chart on it.)
                // -----------------------------------------------------------------
                Worksheet chartSheet = workbook.Worksheets.Add("MyChartSheet");

                // Put a label in cell A1 to serve as the bookmark destination.
                chartSheet.Cells["A1"].PutValue("Chart Sheet Title");

                // Add a chart to the new sheet and bind it to the data on the first sheet.
                int chartSheetChartIdx = chartSheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart sheetChart = chartSheet.Charts[chartSheetChartIdx];
                sheetChart.NSeries.Add("DataSheet!B2:B4", true);
                sheetChart.NSeries.CategoryData = "DataSheet!A2:A4";
                sheetChart.Title.Text = "Chart Sheet Chart";

                // -----------------------------------------------------------------
                // 4. Create a PDF bookmark that points to cell A1 of the chart sheet.
                // -----------------------------------------------------------------
                PdfBookmarkEntry chartSheetBookmark = new PdfBookmarkEntry
                {
                    Text = "Chart Sheet Bookmark",
                    Destination = chartSheet.Cells["A1"], // Destination cell on the chart sheet
                    IsOpen = true,                       // Expand this bookmark when PDF is opened
                    IsCollapse = false                   // Ensure it is not collapsed
                };

                // -----------------------------------------------------------------
                // 5. Configure PDF save options and assign the bookmark.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true, // Each sheet (including the chart sheet) gets its own PDF page
                    Bookmark = chartSheetBookmark
                };

                // -----------------------------------------------------------------
                // 6. Save the workbook as a PDF.
                // -----------------------------------------------------------------
                string outputPath = "ChartSheetBookmark.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
                Console.WriteLine("The PDF contains a bookmark that navigates to cell A1 of the chart sheet.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}