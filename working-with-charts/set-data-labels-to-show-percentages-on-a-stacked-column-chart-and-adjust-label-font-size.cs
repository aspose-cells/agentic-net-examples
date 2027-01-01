// Title: Add percentage data labels with custom font size to a stacked column chart using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells show only percentage labels on a stacked column chart | How to set font size for chart data labels in Aspose.Cells .NET | Position data labels inside the end of stacked columns with Aspose.Cells | Aspose.Cells stacked column chart display percentages instead of raw values | Customize data label appearance for stacked column charts in C#
// Tags: aspocells stacked column chart data labels | percentage data labels aspocells | data label font size aspocells | inside end label position aspocells | columnstacked chart label formatting aspocells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, fills it with category and series data, adds a ColumnStacked chart, and configures each series' DataLabels to show only percentages, hide values, category and series names, position the labels inside the end of the columns, and set the label font to 10‑point black before saving the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate sample data for a stacked column chart
            // Column A: Categories, Column B: Series 1, Column C: Series 2
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Series1");
            sheet.Cells["C1"].PutValue("Series2");

            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");

            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            sheet.Cells["C2"].PutValue(15);
            sheet.Cells["C3"].PutValue(25);
            sheet.Cells["C4"].PutValue(35);

            // Add a stacked column chart to the worksheet
            // Use ColumnStacked as the correct enum value for a stacked column chart
            int chartIndex = sheet.Charts.Add(ChartType.ColumnStacked, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Add the first series (Series1)
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries[0].Name = "Series1";

            // Add the second series (Series2)
            chart.NSeries.Add("C2:C4", true);
            chart.NSeries[1].Name = "Series2";

            // Set the category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A4";

            // Configure data labels for each series
            foreach (Series series in chart.NSeries)
            {
                // Access the DataLabels object
                DataLabels dataLabels = series.DataLabels;

                // Show percentages only (hide raw values)
                dataLabels.ShowPercentage = true;
                dataLabels.ShowValue = false;
                dataLabels.ShowCategoryName = false;
                dataLabels.ShowSeriesName = false;

                // Position the labels inside the end of each stacked column
                dataLabels.Position = LabelPositionType.InsideEnd;

                // Adjust the font size and color of the labels
                dataLabels.Font.Size = 10; // points
                dataLabels.Font.Color = Color.Black;
            }

            // Ensure the output directory exists
            string outputPath = "StackedColumnChartWithPercentLabels.xlsx";
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook to a file
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
