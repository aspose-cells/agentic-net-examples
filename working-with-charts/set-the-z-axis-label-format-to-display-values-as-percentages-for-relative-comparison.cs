using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ZAxisPercentageDemo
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

                // -------------------------------------------------
                // Populate sample data for a 3‑D column chart
                // -------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["D1"].PutValue("Series 3");

                // Category labels
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Series values (these will be interpreted as percentages later)
                sheet.Cells["B2"].PutValue(0.10); // 10%
                sheet.Cells["B3"].PutValue(0.25); // 25%
                sheet.Cells["B4"].PutValue(0.40); // 40%
                sheet.Cells["B5"].PutValue(0.15); // 15%

                sheet.Cells["C2"].PutValue(0.20);
                sheet.Cells["C3"].PutValue(0.30);
                sheet.Cells["C4"].PutValue(0.35);
                sheet.Cells["C5"].PutValue(0.15);

                sheet.Cells["D2"].PutValue(0.30);
                sheet.Cells["D3"].PutValue(0.20);
                sheet.Cells["D4"].PutValue(0.15);
                sheet.Cells["D5"].PutValue(0.35);

                // -------------------------------------------------
                // Add a 3‑D column chart
                // -------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column3D, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series (B2:D5) and categories (A2:A5)
                chart.NSeries.Add("B2:D5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // -------------------------------------------------
                // Configure the Z (depth) axis to display values as percentages
                // -------------------------------------------------
                // In a 3‑D chart the depth axis is accessed via SeriesAxis.
                // Use TickLabels.NumberFormat to set the display format.
                chart.SeriesAxis.TickLabels.NumberFormat = "0%";

                // (Optional) Show data labels so the effect can be seen directly on the series
                chart.NSeries[0].DataLabels.ShowValue = true;
                chart.NSeries[1].DataLabels.ShowValue = true;
                chart.NSeries[2].DataLabels.ShowValue = true;

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "ZAxisPercentageChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The Z‑axis of the 3‑D column chart now displays values as percentages.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}