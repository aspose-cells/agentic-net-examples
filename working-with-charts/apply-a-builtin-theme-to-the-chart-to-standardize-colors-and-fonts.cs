// Title: How to apply a built-in monochromatic theme and standardized fonts to a column chart using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells example to apply a built-in theme to a column chart | how to change chart series colors to a monochromatic palette with Aspose.Cells | setting chart title and axis fonts using theme colors in Aspose.Cells C# | apply built-in theme and standard fonts to an Excel chart using Aspose.Cells .NET | Aspose.Cells change chart legend font to a theme color in C#
// Tags: apply built-in theme Aspose.Cells chart | change chart colors monochromatic palette Aspose.Cells | set chart title font theme Aspose.Cells | customize legend font theme Aspose.Cells | format axis titles font Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

// The sample creates a workbook, fills it with month and sales data, adds a column chart, assigns the data range, applies the built-in MonochromaticPalette6 to all series, and standardizes the title, legend, and axis fonts using Calibri and theme colors before saving the file as ChartWithBuiltInTheme.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Month");
            worksheet.Cells["B1"].PutValue("Sales");

            string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
            double[] sales = { 1200, 1500, 1800, 1300, 1700 };

            for (int i = 0; i < months.Length; i++)
            {
                worksheet.Cells[i + 1, 0].PutValue(months[i]);   // Column A
                worksheet.Cells[i + 1, 1].PutValue(sales[i]);   // Column B
            }

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B6", true);          // Values
            chart.NSeries.CategoryData = "A2:A6";      // Categories

            // ------------------------------------------------------------
            // Apply a built‑in theme to standardize colors and fonts
            // ------------------------------------------------------------

            // 1. Apply a monochromatic color palette to all series.
            //    This standardizes the series colors using a built‑in theme.
            chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette6);

            // 2. Standardize fonts using theme colors.
            //    Title
            chart.Title.Text = "Monthly Sales";
            chart.Title.Font.Name = "Calibri";
            chart.Title.Font.Size = 14;
            chart.Title.Font.IsBold = true;
            chart.Title.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);

            //    Legend
            chart.Legend.Font.Name = "Calibri";
            chart.Legend.Font.Size = 11;
            chart.Legend.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);

            //    Category (X) Axis
            chart.CategoryAxis.Title.Text = "Month";
            chart.CategoryAxis.Title.Font.Name = "Calibri";
            chart.CategoryAxis.Title.Font.Size = 12;
            chart.CategoryAxis.Title.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);

            //    Value (Y) Axis
            chart.ValueAxis.Title.Text = "Sales";
            chart.ValueAxis.Title.Font.Name = "Calibri";
            chart.ValueAxis.Title.Font.Size = 12;
            chart.ValueAxis.Title.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);

            // Save the workbook with the themed chart
            string outputPath = "ChartWithBuiltInTheme.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
