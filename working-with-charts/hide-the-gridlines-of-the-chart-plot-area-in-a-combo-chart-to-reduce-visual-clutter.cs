using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideChartPlotAreaGridlines
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the combo chart
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["C1"].PutValue("Growth %");

                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(170);
                sheet.Cells["B5"].PutValue(200);

                sheet.Cells["C2"].PutValue(5);
                sheet.Cells["C3"].PutValue(7);
                sheet.Cells["C4"].PutValue(6);
                sheet.Cells["C5"].PutValue(8);

                // Add a combo chart (Column + Line)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // First series – Column (Sales)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Sales";

                // Second series – Line (Growth %)
                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Growth %";
                chart.NSeries[1].Type = ChartType.Line; // Combo effect

                // Set category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Hide major gridlines on both axes to reduce visual clutter
                chart.ValueAxis.MajorGridLines.IsVisible = false;
                chart.CategoryAxis.MajorGridLines.IsVisible = false;

                // Save the workbook
                string outputPath = "ComboChart_NoGridlines.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'. Gridlines in the chart plot area are hidden.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}