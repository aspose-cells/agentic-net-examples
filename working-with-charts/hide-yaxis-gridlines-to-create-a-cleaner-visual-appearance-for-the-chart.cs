// Title: Hide Y‑axis major and minor gridlines in a column chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide value axis major gridlines in column chart | remove Y axis minor gridlines from chart with Aspose.Cells .NET | set chart ValueAxis gridlines visibility to false using Aspose.Cells | clean up column chart appearance by disabling Y‑axis gridlines in C# | Aspose.Cells hide Y‑axis gridlines example code | how to turn off major and minor gridlines on chart axis in Aspose.Cells
// Tags: Aspose.Cells hide chart Y‑axis gridlines | C# set ValueAxis MajorGridLines.IsVisible false | Aspose.Cells column chart gridline visibility | disable chart axis gridlines Aspose.Cells .NET | clean chart appearance Aspose.Cells XLSX

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace HideYAxisGridlinesDemo
{
    // The example creates a workbook, adds sample data and a column chart, then disables both major and minor gridlines on the chart's Y‑axis (ValueAxis) to produce a cleaner visual before saving the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            // Column A – Category labels
            // Column B – Values
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Q1");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Q2");
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["A4"].PutValue("Q3");
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["A5"].PutValue("Q4");
            sheet.Cells["B5"].PutValue(200);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            // Series values are in B2:B5, categories are in A2:A5
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // Optional: set a title for the chart
            chart.Title.Text = "Quarterly Sales";
            chart.Title.IsVisible = true;

            // Hide Y‑axis (value axis) major gridlines for a cleaner look
            // The ValueAxis represents the Y‑axis in a column chart
            if (chart.ValueAxis != null && chart.ValueAxis.MajorGridLines != null)
            {
                chart.ValueAxis.MajorGridLines.IsVisible = false;
            }

            // Also hide minor gridlines if they are present (optional)
            if (chart.ValueAxis != null && chart.ValueAxis.MinorGridLines != null)
            {
                chart.ValueAxis.MinorGridLines.IsVisible = false;
            }

            // Save the workbook to a file
            string outputPath = "HideYAxisGridlines.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
    }
}
