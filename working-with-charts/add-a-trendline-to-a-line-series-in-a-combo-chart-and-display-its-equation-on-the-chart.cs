// Title: Create a combo chart with column and line series and add a red dashed linear trendline that displays its equation using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add linear trendline to line series in a combo chart and show equation | how to set trendline color and dash style in an Aspose.Cells chart | save a combo chart with column and line series to XLSX using Aspose.Cells .NET | display trendline equation on a profit series in an Aspose.Cells workbook | example of adding a trendline to a line series in a combo chart with Aspose.Cells
// Tags: combo chart line series Aspose.Cells | linear trendline insertion C# Aspose.Cells | trendline equation display Aspose.Cells | trendline visual style red dash Aspose.Cells | export XLSX combo chart Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

// The sample creates a workbook, populates month, sales, and profit data, builds a combo chart (column for sales, line for profit), converts the profit series to a line type, adds a linear trendline with a red dashed line, shows the equation on the chart, and saves the result as ComboChartWithTrendline.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // Populate sample data for a combo chart
            // -------------------------------------------------
            // Category (Month) labels
            worksheet.Cells["A1"].PutValue("Month");
            worksheet.Cells["A2"].PutValue("Jan");
            worksheet.Cells["A3"].PutValue("Feb");
            worksheet.Cells["A4"].PutValue("Mar");
            worksheet.Cells["A5"].PutValue("Apr");

            // Column series data (Sales)
            worksheet.Cells["B1"].PutValue("Sales");
            worksheet.Cells["B2"].PutValue(120);
            worksheet.Cells["B3"].PutValue(150);
            worksheet.Cells["B4"].PutValue(170);
            worksheet.Cells["B5"].PutValue(200);

            // Line series data (Profit)
            worksheet.Cells["C1"].PutValue("Profit");
            worksheet.Cells["C2"].PutValue(30);
            worksheet.Cells["C3"].PutValue(45);
            worksheet.Cells["C4"].PutValue(50);
            worksheet.Cells["C5"].PutValue(65);

            // -------------------------------------------------
            // Add a Combo chart (Column + Line)
            // -------------------------------------------------
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = worksheet.Charts[chartIndex];
            chart.Title.Text = "Sales and Profit";

            // First series – Column (Sales)
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries[0].Name = "Sales";

            // Second series – Line (Profit)
            chart.NSeries.Add("C2:C5", true);
            Series lineSeries = chart.NSeries[1];
            lineSeries.Name = "Profit";
            lineSeries.Type = ChartType.Line; // Change series type to Line

            // -------------------------------------------------
            // Add a linear trendline to the line series
            // -------------------------------------------------
            int trendlineIdx = lineSeries.TrendLines.Add(TrendlineType.Linear);
            Trendline trendline = lineSeries.TrendLines[trendlineIdx];
            trendline.Name = "Profit Trend";
            trendline.DisplayEquation = true;   // Show equation on the chart
            trendline.DisplayRSquared = false;  // Hide R‑squared (optional)

            // Optional visual formatting for the trendline
            trendline.Color = Color.Red;
            trendline.DashType = MsoLineDashStyle.Dash;
            trendline.Weight = WeightType.WideLine; // Use enum for line thickness

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "ComboChartWithTrendline.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
