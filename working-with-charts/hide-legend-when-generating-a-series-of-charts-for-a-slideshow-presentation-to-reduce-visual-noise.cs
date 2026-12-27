using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace HideLegendInCharts
{
    class Program
    {
        static void Main(string[] args)
        {
            // Output file names
            const string outputXlsx = "SlideshowCharts.xlsx";
            const string outputPdf = "SlideshowCharts.pdf";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Generate three worksheets, each with a chart
                for (int sheetIndex = 0; sheetIndex < 3; sheetIndex++)
                {
                    // Add a new worksheet (the first one already exists)
                    Worksheet sheet = sheetIndex == 0
                        ? workbook.Worksheets[0]
                        : workbook.Worksheets[workbook.Worksheets.Add()];

                    // Name the worksheet
                    sheet.Name = $"Slide{sheetIndex + 1}";

                    // Populate sample data
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    for (int row = 2; row <= 6; row++)
                    {
                        sheet.Cells[$"A{row}"].PutValue($"Item {row - 1}");
                        sheet.Cells[$"B{row}"].PutValue((sheetIndex + 1) * row * 10);
                    }

                    // Add a column chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 1, 25, 15);
                    Chart chart = sheet.Charts[chartIndex];

                    // Set the data range for the chart using the actual sheet name
                    chart.NSeries.Add($"={sheet.Name}!$B$2:$B$6", true);
                    chart.NSeries.CategoryData = $"={sheet.Name}!$A$2:$A$6";

                    // Chart title
                    chart.Title.Text = $"Slide {sheetIndex + 1} – Sample Column Chart";

                    // Hide the legend
                    chart.ShowLegend = false;

                    // Additional visual tweaks (legend position irrelevant when hidden)
                    chart.Legend.Position = LegendPositionType.Bottom;
                    chart.PlotArea.Area.ForegroundColor = System.Drawing.Color.White;
                    chart.ChartArea.Area.ForegroundColor = System.Drawing.Color.White;
                    chart.ChartArea.Border.IsVisible = false;
                    chart.PlotArea.Border.IsVisible = false;
                }

                // Save the workbook as XLSX
                workbook.Save(outputXlsx, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as {outputXlsx}");

                // Save the workbook as PDF
                workbook.Save(outputPdf, SaveFormat.Pdf);
                Console.WriteLine($"Workbook also saved as {outputPdf}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}