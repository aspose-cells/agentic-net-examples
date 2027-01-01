// Title: Generate an Excel combo chart with column, line, and area series on separate primary and secondary axes using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells create combo chart with column, line and area series | How to assign a secondary axis to a line series in Aspose.Cells | Add multiple chart types to one Excel chart using Aspose.Cells .NET | Set category axis range for combo chart in Aspose.Cells C# | Customize axis titles and fonts in an Aspose.Cells chart programmatically
// Tags: aspocells combo chart creation csharp | column line area series aspocells | dual axis chart series aspocells | category axis data setting aspocells | axis title formatting aspocells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ComboChartDemo
{
    // The example creates a new Workbook, fills cells A2‑A6 with month labels and B‑D columns with sales, profit, and expenses data, adds a Column chart, then adds three series—column (primary axis), line (secondary axis), and area (secondary axis)—assigns the category range A2:A6, optionally formats the value and category axes titles and fonts, and saves the workbook as ComboChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                // Categories (X‑axis)
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["A6"].PutValue("May");

                // Column series data (e.g., Sales)
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(130);
                sheet.Cells["B6"].PutValue(170);

                // Line series data (e.g., Profit)
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(50);
                sheet.Cells["C5"].PutValue(35);
                sheet.Cells["C6"].PutValue(55);

                // Area series data (e.g., Expenses)
                sheet.Cells["D2"].PutValue(70);
                sheet.Cells["D3"].PutValue(80);
                sheet.Cells["D4"].PutValue(90);
                sheet.Cells["D5"].PutValue(60);
                sheet.Cells["D6"].PutValue(85);

                // 3. Add a combo chart (initially a Column chart)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales, Profit & Expenses";

                // 4. Add the three series to the chart
                // Column series (primary axis)
                int colSeriesIdx = chart.NSeries.Add("B2:B6", true);
                Series colSeries = chart.NSeries[colSeriesIdx];
                colSeries.Name = "Sales";
                colSeries.Type = ChartType.Column;
                colSeries.PlotOnSecondAxis = false; // Primary axis

                // Line series (secondary axis)
                int lineSeriesIdx = chart.NSeries.Add("C2:C6", true);
                Series lineSeries = chart.NSeries[lineSeriesIdx];
                lineSeries.Name = "Profit";
                lineSeries.Type = ChartType.Line;
                lineSeries.PlotOnSecondAxis = true; // Secondary axis

                // Area series (secondary axis)
                int areaSeriesIdx = chart.NSeries.Add("D2:D6", true);
                Series areaSeries = chart.NSeries[areaSeriesIdx];
                areaSeries.Name = "Expenses";
                areaSeries.Type = ChartType.Area;
                areaSeries.PlotOnSecondAxis = true; // Secondary axis

                // 5. Set category (X) axis data for all series
                chart.NSeries.CategoryData = "A2:A6";

                // Optional: format axes for better readability
                // Primary (left) value axis
                chart.ValueAxis.Title.Text = "Sales (Units)";
                chart.ValueAxis.Title.Font.Color = Color.DarkBlue;
                chart.ValueAxis.Title.Font.Size = 10;

                // Category axis (X)
                chart.CategoryAxis.Title.Text = "Month";
                chart.CategoryAxis.Title.Font.Size = 10;

                // Note: Secondary axis title property may not be available in older versions.
                // If present, you can set it similarly:
                // chart.SecondaryValueAxis.Title.Text = "Profit / Expenses";

                // 6. Save the workbook
                string outFile = "ComboChart.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Combo chart created successfully and saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the combo chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
