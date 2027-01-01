// Title: Export a scatter chart to PDF with exact dimensions and resolution using Aspose.Cells for .NET
// Common Searches: how to export a scatter chart to PDF with exact size using Aspose.Cells in C# | preserving chart dimensions and resolution when saving Excel charts as PDF with Aspose.Cells | setting chart object width and height before PDF conversion in Aspose.Cells | using PdfSaveOptions to keep chart quality in PDF output Aspose.Cells | generate PDF/A-1b compliant PDF from Excel workbook containing scatter chart Aspose.Cells
// Tags: scatter chart PDF generation Aspose.Cells | chart object dimensions Aspose.Cells | PdfSaveOptions OnePagePerSheet Aspose.Cells | PDF/A-1b compliance Aspose.Cells | export Excel chart to high‑resolution PDF Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

// The example creates a workbook, fills it with X/Y data, adds a scatter chart, explicitly sets the chart object's width and height to maintain visual size, configures PdfSaveOptions (including OnePagePerSheet and PDF/A-1b compliance), and saves the workbook as a PDF, preserving the chart's dimensions and resolution.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and populate it with sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Header
            sheet.Cells["A1"].PutValue("X");
            sheet.Cells["B1"].PutValue("Y");

            // Sample data (10 points)
            for (int i = 0; i < 10; i++)
            {
                sheet.Cells[i + 1, 0].PutValue(i);                     // X values: 0..9
                sheet.Cells[i + 1, 1].PutValue(Math.Pow(i, 2));      // Y values: square of X
            }

            // -----------------------------------------------------------------
            // 2. Add a scatter chart and bind it to the data range.
            // -----------------------------------------------------------------
            // Parameters: chart type, upper‑left row, upper‑left column,
            // lower‑right row, lower‑right column (in cells)
            int chartIndex = sheet.Charts.Add(ChartType.Scatter, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Bind series data
            chart.NSeries.Add("B2:B11", true);          // Y values
            chart.NSeries.CategoryData = "A2:A11";      // X values
            chart.Title.Text = "Scatter Plot Example";

            // -----------------------------------------------------------------
            // 3. Preserve the exact visual size of the chart.
            // -----------------------------------------------------------------
            // Width and Height are expressed in points.
            chart.ChartObject.Width = 600;   // Desired width
            chart.ChartObject.Height = 400;  // Desired height

            // Position the chart within the worksheet.
            chart.ChartObject.UpperLeftRow = 5;      // Starting row (0‑based)
            chart.ChartObject.UpperLeftColumn = 0;   // Starting column (0‑based)

            // -----------------------------------------------------------------
            // 4. Configure PDF save options to keep the chart resolution.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: enforce PDF/A‑1b compliance (useful for archiving).
                Compliance = PdfCompliance.PdfA1b,

                // Ensure each worksheet is saved on a single PDF page.
                OnePagePerSheet = true
            };

            // -----------------------------------------------------------------
            // 5. Save the workbook as a PDF file.
            // -----------------------------------------------------------------
            string outputPdf = "ScatterChart.pdf";
            workbook.Save(outputPdf, pdfOptions);

            Console.WriteLine($"Scatter chart successfully exported to PDF: {outputPdf}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while exporting the scatter chart to PDF:");
            Console.WriteLine(ex.Message);
        }
    }
}
