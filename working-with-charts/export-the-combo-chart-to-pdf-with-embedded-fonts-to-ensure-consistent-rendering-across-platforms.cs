// Title: Export a column‑line combo chart to PDF with embedded fonts using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export combo chart to PDF with embedded fonts | Save Excel workbook as PDF with chart and font embedding using Aspose.Cells | Generate PDF from workbook that contains a column and line combo chart in C# | PdfSaveOptions font embedding example for Aspose.Cells | Export Excel combo chart to PDF ensuring consistent rendering across platforms
// Tags: combo chart PDF export Aspose.Cells | font embedding with PdfSaveOptions | C# export Excel chart to PDF | Aspose.Cells chart rendering to PDF | PDF generation with embedded fonts .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportComboChartToPdf
{
    // The example creates a workbook, fills it with sales and profit data, adds a column‑line combo chart, configures PdfSaveOptions (which embed fonts by default), and saves the workbook as a PDF file named 'ComboChart_EmbeddedFonts.pdf' to guarantee consistent chart appearance on any platform.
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

                // -----------------------------------------------------------------
                // 2. Populate sample data for the combo chart
                // -----------------------------------------------------------------
                // Header
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["C1"].PutValue("Profit");

                // Data rows
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] sales = { 15000, 18000, 21000, 19000, 23000, 25000 };
                double[] profit = { 3000, 3500, 4000, 3800, 4200, 4600 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(months[i]);      // Column A
                    sheet.Cells[i + 1, 1].PutValue(sales[i]);      // Column B
                    sheet.Cells[i + 1, 2].PutValue(profit[i]);     // Column C
                }

                // -----------------------------------------------------------------
                // 3. Add a Combo chart (Column + Line)
                // -----------------------------------------------------------------
                // Add a chart object: primary chart type Column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 22, 10);
                Chart chart = sheet.Charts[chartIndex];

                // First series – Sales (Column)
                chart.NSeries.Add("B2:B7", true);
                chart.NSeries[0].Name = "Sales";

                // Second series – Profit (Line)
                chart.NSeries.Add("C2:C7", true);
                chart.NSeries[1].Name = "Profit";
                chart.NSeries[1].Type = ChartType.Line; // Set second series as line

                // Set the chart title
                chart.Title.Text = "Monthly Sales & Profit (Combo Chart)";

                // Assign the secondary axis to the line series (if supported)
                // chart.NSeries[1].IsOnSecondaryAxis = true;

                // Optional: format axes for better readability
                chart.CategoryAxis.Title.Text = "Month";
                chart.ValueAxis.Title.Text = "Sales (USD)";
                // chart.SecondaryValueAxis.Title.Text = "Profit (USD)"; // Uncomment if the property exists in your version

                // -----------------------------------------------------------------
                // 4. Configure PDF save options (default options embed fonts automatically)
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // You can set additional options here if needed, e.g. compliance level
                    // Compliance = PdfCompliance.PdfA1b
                };

                // -----------------------------------------------------------------
                // 5. Save the workbook (including the chart) as PDF
                // -----------------------------------------------------------------
                string outputPath = "ComboChart_EmbeddedFonts.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Combo chart successfully exported to PDF: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the combo chart to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
