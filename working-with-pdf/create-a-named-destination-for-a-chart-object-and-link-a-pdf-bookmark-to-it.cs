using System;
using Aspose.Cells;
using Aspose.Cells.Charts;          // Required for Chart and ChartType
using Aspose.Cells.Rendering;      // Required for PDF bookmark classes

namespace ChartPdfBookmarkDemo
{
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
                sheet.Name = "Data";

                // -----------------------------------------------------------------
                // 2. Populate some sample data for the chart
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] sales = { 1200, 1500, 1800, 1300, 1700 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(months[i]);   // Column A
                    sheet.Cells[i + 2, 1].PutValue(sales[i]);   // Column B
                }

                // -----------------------------------------------------------------
                // 3. Add a column chart that uses the data above
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 22, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Name = "SalesChart";                     // Named destination will use this name
                chart.Title.Text = "Monthly Sales";

                // Set the data range for the chart
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Optional: format the chart title
                chart.Title.Font.Size = 14;
                chart.Title.Font.IsBold = true;

                // -----------------------------------------------------------------
                // 4. Create a PDF bookmark that points to the chart via a named destination
                // -----------------------------------------------------------------
                PdfBookmarkEntry chartBookmark = new PdfBookmarkEntry
                {
                    Text = "Sales Chart",               // Text shown in PDF bookmarks pane
                    DestinationName = chart.Name,       // Named destination referencing the chart
                    Destination = sheet.Cells["A1"],    // Required cell for the destination
                    IsOpen = true
                };

                // -----------------------------------------------------------------
                // 5. Configure PDF save options with the bookmark hierarchy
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
                Console.WriteLine("Open the PDF and expand the bookmarks pane to see the 'Sales Chart' entry.");
                Console.WriteLine("Clicking the bookmark will navigate directly to the chart.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}