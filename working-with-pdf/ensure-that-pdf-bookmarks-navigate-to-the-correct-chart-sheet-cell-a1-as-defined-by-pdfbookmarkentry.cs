// Title: Generate a PDF with a bookmark that jumps to cell A1 of a chart worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create PDF bookmark that points to worksheet cell A1 | How to set PdfBookmarkEntry destination to a chart sheet cell in Aspose.Cells | Saving a workbook as PDF with a bookmark to the first cell of a chart sheet using Aspose.Cells | C# Aspose.Cells PDF export with one page per sheet and bookmark navigation | Add PDF bookmark to a chart worksheet in Aspose.Cells .NET example
// Tags: Aspose.Cells PDF bookmark destination cell | C# PdfSaveOptions chart worksheet bookmark | Aspose.Cells export chart to PDF with bookmark | PDF bookmark to worksheet cell A1 Aspose.Cells | One page per sheet PDF option Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;          // Required for Chart and ChartType
using Aspose.Cells.Rendering;      // Required for PdfSaveOptions and PdfBookmarkEntry

namespace PdfBookmarkChartExample
{
    // The example creates a workbook, fills it with sample data, adds a column chart, defines a PdfBookmarkEntry that targets cell A1 of the worksheet containing the chart, configures PdfSaveOptions with the bookmark and one-page-per-sheet setting, saves the workbook as a PDF, and verifies the file creation.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output PDF file path
            string outputPdfPath = Path.Combine(Directory.GetCurrentDirectory(), "ChartBookmark.pdf");

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 1. Create a new workbook and populate data for the chart
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Header
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                // Sample data
                string[] months = { "Jan", "Feb", "Mar", "Apr" };
                double[] sales = { 1200, 1500, 1100, 1800 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(months[i]);   // Column A
                    sheet.Cells[i + 2, 1].PutValue(sales[i]);   // Column B
                }

                // ------------------------------------------------------------
                // 2. Add a chart that uses the data above
                // ------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.SetChartDataRange("A1:B5", true);
                chart.Title.Text = "Quarterly Sales";

                // ------------------------------------------------------------
                // 3. Create a PDF bookmark that points to cell A1 of the chart sheet
                // ------------------------------------------------------------
                // The bookmark will navigate to cell A1 of the worksheet containing the chart.
                PdfBookmarkEntry bookmarkRoot = new PdfBookmarkEntry
                {
                    Text = "Chart Sheet Start",
                    Destination = sheet.Cells["A1"],   // Cell A1 on the worksheet containing the chart
                    IsOpen = true                     // Expand the bookmark when PDF is opened
                };

                // ------------------------------------------------------------
                // 4. Configure PDF save options with the bookmark
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,   // Optional: one PDF page per worksheet
                    Bookmark = bookmarkRoot
                };

                // ------------------------------------------------------------
                // 5. Save the workbook as PDF
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                // ------------------------------------------------------------
                // 6. Verify that the file was created
                // ------------------------------------------------------------
                if (File.Exists(outputPdfPath))
                {
                    Console.WriteLine($"PDF successfully created at: {outputPdfPath}");
                    Console.WriteLine("Open the PDF and verify that the bookmark 'Chart Sheet Start' navigates to cell A1 of the chart sheet.");
                }
                else
                {
                    Console.WriteLine("Error: PDF file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An exception occurred while generating the PDF with bookmarks:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
