using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartGradientDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart.
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["B3"].PutValue(55);
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B4"].PutValue(80);

                // Add a column chart to the worksheet.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart.
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // ------------------------------------------------------------
                // Configure a linear two‑color gradient for the chart background.
                // ------------------------------------------------------------

                // Access the chart's area (the whole chart background) and its fill format.
                // ChartArea does not expose FillFormat directly; use its Area property.
                FillFormat fill = chart.ChartArea.Area.FillFormat;

                // Set the fill type to Gradient.
                fill.FillType = FillType.Gradient;

                // Define two contrasting colors.
                Color colorStart = Color.Black; // Dark color.
                Color colorEnd   = Color.White; // Light color.

                // Apply a horizontal linear gradient (left to right).
                fill.SetTwoColorGradient(colorStart, colorEnd, GradientStyleType.Horizontal, 1);

                // Save the workbook to a file.
                string outputPath = "ChartWithLinearGradient.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with gradient background:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}