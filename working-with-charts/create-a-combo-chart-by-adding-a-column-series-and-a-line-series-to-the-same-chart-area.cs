// Title: Create a combo chart with column and line series in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add a line series to an existing column chart | generate a combo chart with sales and profit data using Aspose.Cells | set chart title and axis labels for a combo chart in Aspose.Cells .NET | customize marker style for a line series in Aspose.Cells chart | save an Excel workbook with a combo chart as .xlsx using Aspose.Cells
// Tags: Aspose.Cells create combo chart | Aspose.Cells column series data range | Aspose.Cells line series type conversion | Aspose.Cells chart marker customization | Aspose.Cells set chart and axis titles | Aspose.Cells save workbook as xlsx

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ComboChartExample
{
    // The example builds a new workbook, fills columns with quarterly sales and profit values, adds a column chart, inserts a column series for sales and a line series for profit (changing its type to Line), customizes the line markers, assigns chart and axis titles, and saves the result as ComboChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data
                // Column A – Categories
                worksheet.Cells["A1"].PutValue("Quarter");
                worksheet.Cells["A2"].PutValue("Q1");
                worksheet.Cells["A3"].PutValue("Q2");
                worksheet.Cells["A4"].PutValue("Q3");
                worksheet.Cells["A5"].PutValue("Q4");

                // Column B – Values for Column series
                worksheet.Cells["B1"].PutValue("Sales");
                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(150);
                worksheet.Cells["B4"].PutValue(180);
                worksheet.Cells["B5"].PutValue(200);

                // Column C – Values for Line series
                worksheet.Cells["C1"].PutValue("Profit");
                worksheet.Cells["C2"].PutValue(30);
                worksheet.Cells["C3"].PutValue(45);
                worksheet.Cells["C4"].PutValue(55);
                worksheet.Cells["C5"].PutValue(70);

                // Add a combo chart (initially a Column chart) to the worksheet
                // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the category (X‑axis) data for the chart
                chart.NSeries.CategoryData = "A2:A5";

                // Add the first series (Column series) using data from column B
                int columnSeriesIdx = chart.NSeries.Add("B2:B5", true);
                Series columnSeries = chart.NSeries[columnSeriesIdx];
                columnSeries.Name = "Sales";
                // Column series uses the default ChartType.Column, no need to change

                // Add the second series (Line series) using data from column C
                int lineSeriesIdx = chart.NSeries.Add("C2:C5", true);
                Series lineSeries = chart.NSeries[lineSeriesIdx];
                lineSeries.Name = "Profit";
                lineSeries.Type = ChartType.Line; // Convert this series to a line

                // Optional: customize line series appearance
                lineSeries.Marker.MarkerStyle = ChartMarkerType.Circle;
                // Size property is not available in the current API version; omitted.
                lineSeries.Marker.ForegroundColor = Color.DarkBlue;
                lineSeries.Marker.BackgroundColor = Color.LightBlue;

                // Optional: set chart title and axis titles
                chart.Title.Text = "Quarterly Sales and Profit";
                chart.Title.Font.Size = 12;
                chart.CategoryAxis.Title.Text = "Quarter";
                chart.ValueAxis.Title.Text = "Amount";

                // Save the workbook to a file
                string outputPath = "ComboChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Combo chart created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the combo chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
