// Title: Export a column chart to PDF and align it to the top‑left corner with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export chart to PDF positioned at top left of the page | How to set chart alignment to left top when using Chart.ToPdf in Aspose.Cells | C# code to place an Excel chart in the top‑left corner of a generated PDF with Aspose.Cells | Using PageLayoutAlignmentType to align charts during PDF export in Aspose.Cells | Align column chart to page margins while converting worksheet to PDF in .NET
// Tags: chart topdf alignment Aspose.Cells | export chart to pdf c# Aspose.Cells | PageLayoutAlignmentType left top Aspose.Cells | position chart on pdf page Aspose.Cells | column chart pdf export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartToPdfTopLeftAlignment
{
    // The example creates a workbook, fills it with sample data, adds a column chart, defines standard Letter page dimensions, and then calls Chart.ToPdf with PageLayoutAlignmentType.Left and PageLayoutAlignmentType.Top to export the chart to a PDF file positioned at the top‑left corner of the page.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the resulting PDF file
            string pdfPath = Path.Combine(Environment.CurrentDirectory, "ChartTopLeftAligned.pdf");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");

                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["B4"].PutValue(25);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories
                chart.Title.Text = "Fruit Quantities";

                // 5. Define PDF page size (in inches) – standard Letter size
                float pageWidthInches = 8.5f;
                float pageHeightInches = 11f;

                // 6. Align the chart to the top‑left corner of the PDF page
                //    Horizontal alignment: Left, Vertical alignment: Top
                chart.ToPdf(pdfPath,
                            pageWidthInches,
                            pageHeightInches,
                            PageLayoutAlignmentType.Left,
                            PageLayoutAlignmentType.Top);

                Console.WriteLine($"Chart successfully exported to PDF with top‑left alignment:");
                Console.WriteLine(pdfPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the chart to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
