// Title: Export a column chart to a PDF file with A4 portrait size using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export chart to PDF with A4 portrait page size | How to set custom page dimensions when saving a chart as PDF in Aspose.Cells | Aspose.Cells Chart.ToPdf overload for A4 size and centered alignment in .NET | Export column chart to PDF with specific width and height using Aspose.Cells C# | Generate PDF of an Excel chart with A4 portrait layout using Aspose.Cells library
// Tags: Aspose.Cells chart ToPdf custom dimensions | C# export column chart as PDF | PDF generation with A4 page size using Aspose.Cells | center alignment for chart PDF Aspose.Cells | Aspose.Cells PDF export of Excel chart

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportChartToPdf
{
    // The example creates a workbook, adds sample fruit sales data, builds a column chart, defines A4 dimensions in inches, and uses the Chart.ToPdf overload with alignment parameters to export the chart as a centered PDF in portrait orientation, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting PDF will be saved
            const string outputPdfPath = "Chart_A4_Portrait.pdf";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(20);

                // 3. Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories
                chart.Title.Text = "Fruit Sales";

                // 5. Define A4 page size in inches (8.27 x 11.69) and portrait orientation
                const float a4WidthInches = 8.27f;
                const float a4HeightInches = 11.69f;

                // 6. Export the chart to PDF using the overload that allows page size and alignment
                chart.ToPdf(
                    outputPdfPath,
                    a4WidthInches,
                    a4HeightInches,
                    PageLayoutAlignmentType.Center,   // Horizontal alignment on the page
                    PageLayoutAlignmentType.Center    // Vertical alignment on the page
                );

                Console.WriteLine($"Chart successfully exported to PDF: {Path.GetFullPath(outputPdfPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the chart to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
