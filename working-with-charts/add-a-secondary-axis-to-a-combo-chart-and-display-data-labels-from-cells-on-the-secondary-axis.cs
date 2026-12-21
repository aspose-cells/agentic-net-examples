// Title: C# example: build a column‑line combo chart with a secondary axis and cell‑based data labels using Aspose.Cells
// Common Searches: how to create a combo chart with a secondary Y‑axis in Aspose.Cells using C# | C# code to set custom data labels from worksheet range for a line series in a combo chart | example of column and line chart combination with profit labels from cells in Aspose.Cells | Aspose.Cells plot profit series on secondary axis and display labels from cells | add custom data labels to secondary axis series in an Excel chart with Aspose.Cells
// Tags: column line combo chart Aspose.Cells C# | secondary value axis for line series Aspose.Cells | assign data label text from worksheet cells Aspose.Cells | custom profit labels on secondary axis .NET | create combo chart with cell‑based labels Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ComboChartWithSecondaryAxis
{
    // The sample creates a workbook, fills it with month, sales, profit, and profit‑label data, adds a column‑line combo chart, moves the profit series to a secondary Y‑axis, configures axis titles, disables default labels, and assigns custom label text from cells D2:D4 to each profit point before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // Populate worksheet data
                // ------------------------------------------------------------
                // Categories (X‑axis)
                cells["A1"].PutValue("Month");
                cells["A2"].PutValue("Jan");
                cells["A3"].PutValue("Feb");
                cells["A4"].PutValue("Mar");

                // Primary series – Sales (displayed as Column)
                cells["B1"].PutValue("Sales");
                cells["B2"].PutValue(120);
                cells["B3"].PutValue(150);
                cells["B4"].PutValue(180);

                // Secondary series – Profit (displayed as Line on secondary axis)
                cells["C1"].PutValue("Profit");
                cells["C2"].PutValue(30);
                cells["C3"].PutValue(45);
                cells["C4"].PutValue(55);

                // Data‑label values for the secondary series (taken from cells)
                cells["D1"].PutValue("Profit Label");
                cells["D2"].PutValue("30k");
                cells["D3"].PutValue("45k");
                cells["D4"].PutValue("55k");

                // ------------------------------------------------------------
                // Create a combo chart (Column + Line)
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // First series – Sales (Column)
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries[0].Name = "Sales";

                // Second series – Profit (Line on secondary axis)
                chart.NSeries.Add("C2:C4", true);
                chart.NSeries[1].Name = "Profit";
                chart.NSeries[1].PlotOnSecondAxis = true;          // Enable secondary Y‑axis
                chart.NSeries[1].Type = ChartType.Line;           // Change series type to Line

                // ------------------------------------------------------------
                // Configure axes
                // ------------------------------------------------------------
                chart.ValueAxis.Title.Text = "Sales (Units)";

                Axis secondaryAxis = chart.SecondValueAxis;
                secondaryAxis.IsVisible = true;
                secondaryAxis.Title.Text = "Profit (Thousands)";

                // ------------------------------------------------------------
                // Show custom data labels for the secondary series
                // ------------------------------------------------------------
                var profitSeries = chart.NSeries[1];
                profitSeries.DataLabels.ShowValue = false;
                profitSeries.DataLabels.ShowCategoryName = false;
                profitSeries.DataLabels.ShowSeriesName = false;
                profitSeries.DataLabels.Font.Size = 10;
                profitSeries.DataLabels.Font.IsBold = true;

                // Assign custom label text from cells D2:D4 to each point
                for (int i = 0; i < profitSeries.Points.Count; i++)
                {
                    string label = cells[$"D{i + 2}"].StringValue; // D2, D3, D4
                    profitSeries.Points[i].DataLabels.Text = label;
                }

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outFile = "ComboChart_SecondaryAxis_WithCellLabels.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
