// Title: Add a PDF bookmark to cell A1 of a chart sheet and export the workbook as PDF using Aspose.Cells for .NET (C#)
// Common Searches: how to create a PdfBookmarkEntry for a chart sheet cell in Aspose.Cells C# | Aspose.Cells export chart sheet to PDF with bookmark pointing to A1 | C# code to add PDF bookmark to Excel chart sheet using Aspose.Cells | save workbook as PDF with chart sheet bookmark using Aspose.Cells for .NET | Aspose.Cells PdfSaveOptions bookmark on chart sheet example
// Tags: PdfBookmarkEntry chart sheet cell A1 | Aspose.Cells export chart sheet to PDF with bookmark | C# Aspose.Cells PDF bookmark configuration | chart sheet PDF generation Aspose.Cells | PdfSaveOptions bookmark assignment Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace PdfBookmarkOnChartSheet
{
    // The sample creates a workbook, adds a data worksheet, inserts a chart sheet with a column chart bound to the data, and builds a PdfBookmarkEntry that targets cell A1 on the chart sheet. The bookmark is set to open automatically, assigned to PdfSaveOptions, and the workbook is saved as a PDF containing the defined bookmark.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();

                // 2. Prepare a data worksheet that will be the source of the chart.
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "DataSheet";

                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("A");
                dataSheet.Cells["B2"].PutValue(10);
                dataSheet.Cells["A3"].PutValue("B");
                dataSheet.Cells["B3"].PutValue(20);
                dataSheet.Cells["A4"].PutValue("C");
                dataSheet.Cells["B4"].PutValue(30);

                // 3. Add a chart sheet (a sheet that contains only a chart).
                // Use SheetType.Chart to create a chart sheet.
                int chartSheetIndex = workbook.Worksheets.Add(SheetType.Chart);
                Worksheet chartSheet = workbook.Worksheets[chartSheetIndex];
                chartSheet.Name = "MyChartSheet";

                // The chart is automatically created on the chart sheet.
                Chart chart = chartSheet.Charts[0];
                chart.Type = ChartType.Column; // set desired chart type

                // Bind the chart to the data range on the data worksheet.
                chart.SetChartDataRange($"{dataSheet.Name}!A1:B4", true);

                // 4. Create a PdfBookmarkEntry that points to cell A1 on the chart sheet.
                PdfBookmarkEntry chartSheetBookmark = new PdfBookmarkEntry
                {
                    Text = "Start of Chart Sheet",
                    Destination = chartSheet.Cells["A1"], // Cell A1 on the chart sheet
                    IsOpen = true // Expand this bookmark when the PDF is opened
                };

                // 5. Assign the bookmark to the PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = chartSheetBookmark
                };

                // 6. Save the workbook as PDF, preserving the bookmark.
                string outputPath = "ChartSheetBookmark.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
                Console.WriteLine("The PDF contains a bookmark that points to cell A1 on the chart sheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
