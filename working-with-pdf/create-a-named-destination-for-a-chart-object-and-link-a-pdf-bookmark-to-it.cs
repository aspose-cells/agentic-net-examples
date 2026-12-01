// Title: Add a PDF bookmark that navigates to a chart using a named destination with Aspose.Cells for .NET (C#)
// Common Searches: how to create a PDF bookmark that points to an Excel chart using Aspose.Cells C# | Aspose.Cells C# save workbook as PDF with chart bookmark and named destination | example of linking a PDF bookmark to a chart object in Aspose.Cells .NET | add hierarchical PDF bookmarks to a chart when exporting Excel to PDF with Aspose.Cells | set PDF bookmark destination to a chart cell using Aspose.Cells PdfSaveOptions C#
// Tags: Aspose.Cells PDF bookmark to chart | named PDF destination Aspose.Cells | PdfSaveOptions chart bookmark C# | export Excel chart as PDF with bookmark | hierarchical PDF bookmarks Aspose.Cells

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Charts;          // Required for Chart and ChartType
using Aspose.Cells.Rendering;      // Required for PDF bookmark classes

namespace AsposeCellsChartBookmarkDemo
{
    // The sample creates a workbook, fills it with data, adds a column chart, defines a PdfBookmarkEntry whose Destination is the cell at the chart's top‑left corner (A6) and assigns a named destination, optionally adds a sub‑bookmark for the data table, attaches the bookmark hierarchy to PdfSaveOptions, and saves the workbook as a PDF containing a clickable bookmark that jumps directly to the chart.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // -----------------------------------------------------------------
                // 2. Populate some sample data for the chart
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // -----------------------------------------------------------------
                // 3. Add a column chart and bind it to the data range
                // -----------------------------------------------------------------
                // The Add method already defines the chart position (rows 5‑20, columns 0‑9)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 9);
                Chart chart = sheet.Charts[chartIndex];
                chart.Name = "SalesChart";
                chart.Title.Text = "Quarterly Sales";
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -----------------------------------------------------------------
                // 4. Create a PDF bookmark entry that points to the chart.
                //    The Destination must be a Cell, so we use the cell that
                //    contains the chart's top‑left corner (A6).
                // -----------------------------------------------------------------
                PdfBookmarkEntry chartBookmark = new PdfBookmarkEntry
                {
                    Text = "Sales Chart",
                    Destination = sheet.Cells["A6"],
                    DestinationName = "ChartDest",
                    IsOpen = true
                };

                // Optional sub‑bookmark demonstrating hierarchy
                PdfBookmarkEntry subEntry = new PdfBookmarkEntry
                {
                    Text = "Chart Data Table",
                    Destination = sheet.Cells["A1"],
                    DestinationName = "DataTableDest",
                    IsOpen = false
                };
                chartBookmark.SubEntry = new ArrayList { subEntry };

                // -----------------------------------------------------------------
                // 5. Configure PDF save options and attach the bookmark hierarchy
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = chartBookmark
                };

                // -----------------------------------------------------------------
                // 6. Save the workbook as PDF
                // -----------------------------------------------------------------
                string outputPath = "ChartWithBookmark.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
                Console.WriteLine("Bookmark 'Sales Chart' points to the chart location via named destination 'ChartDest'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
