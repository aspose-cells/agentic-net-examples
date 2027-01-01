// Title: How to make chart legend entries transparent while preserving font color using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# make chart legend entry background transparent | remove fill from legend entries in Excel chart with Aspose.Cells .NET | keep legend text color unchanged when setting legend background to transparent in Aspose.Cells | set legend entry background mode to transparent in Aspose.Cells chart | Aspose.Cells chart legend formatting without affecting font color
// Tags: legend entry background transparent Aspose.Cells | chart legend formatting C# Aspose.Cells | remove legend fill Aspose.Cells chart | preserve legend font color Aspose.Cells | Aspose.Cells chart customization .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

// The example creates a workbook, adds a column chart with two series, iterates over each series' LegendEntry, sets BackgroundMode to Transparent, assigns a font color, ensures text fill is enabled, and saves the result as LegendNoBackground.xlsx.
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
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Series1");
            worksheet.Cells["C1"].PutValue("Series2");

            worksheet.Cells["A2"].PutValue("Q1");
            worksheet.Cells["A3"].PutValue("Q2");
            worksheet.Cells["A4"].PutValue("Q3");

            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            worksheet.Cells["C2"].PutValue(15);
            worksheet.Cells["C3"].PutValue(25);
            worksheet.Cells["C4"].PutValue(35);

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];

            // Add two series to the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries[0].Name = "Series1";

            chart.NSeries.Add("C2:C4", true);
            chart.NSeries[1].Name = "Series2";

            // Set category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A4";

            // Ensure the legend is visible (default behavior)
            chart.Legend.IsDeleted = false;

            // Remove background fill from each legend entry while preserving text color
            foreach (Series series in chart.NSeries)
            {
                LegendEntry legendEntry = series.LegendEntry;

                // Make the background transparent (no fill)
                legendEntry.BackgroundMode = BackgroundMode.Transparent;

                // Keep the text color unchanged; set to a contrasting color if needed
                legendEntry.Font.Color = Color.Black; // Adjust as required for contrast

                // Ensure the text itself is not set to "no fill"
                legendEntry.IsTextNoFill = false;
            }

            // Save the workbook
            string outputPath = "LegendNoBackground.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
