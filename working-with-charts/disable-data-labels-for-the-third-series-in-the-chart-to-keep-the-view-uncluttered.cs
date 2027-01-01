// Title: Hide data labels for the third series in a column chart using Aspose.Cells for C#
// Common Searches: C# Aspose.Cells hide data labels for a specific chart series | remove data labels from the third series in an Aspose.Cells column chart | Aspose.Cells chart series data labels IsDeleted property example | how to disable data labels on one series in Aspose.Cells C# | programmatically turn off data labels for a single series in Excel chart using Aspose.Cells
// Tags: Aspose.Cells hide series data labels C# | column chart data labels removal Aspose.Cells | NSeries DataLabels IsDeleted usage | disable single series chart labels Aspose.Cells | C# Excel chart formatting Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartDataLabels
{
    // The example creates a workbook with three data series, adds a column chart, enables data labels for the first two series, and disables data labels for the third series by setting its DataLabels.IsDeleted property to true, then saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Categories
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");

                // Series 1
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Series 2
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["C2"].PutValue(15);
                sheet.Cells["C3"].PutValue(25);
                sheet.Cells["C4"].PutValue(35);

                // Series 3
                sheet.Cells["D1"].PutValue("Series 3");
                sheet.Cells["D2"].PutValue(12);
                sheet.Cells["D3"].PutValue(22);
                sheet.Cells["D4"].PutValue(32);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sample Chart with Three Series";

                // Add three series to the chart
                // Series 1
                chart.NSeries.Add("B2:B4", true);
                // Series 2
                chart.NSeries.Add("C2:C4", true);
                // Series 3
                chart.NSeries.Add("D2:D4", true);

                // Set common category data for all series
                chart.NSeries.CategoryData = "A2:A4";

                // Enable data labels for the first two series (optional, just to show they are visible)
                chart.NSeries[0].DataLabels.ShowValue = true;
                chart.NSeries[1].DataLabels.ShowValue = true;

                // Disable data labels for the third series to keep the view uncluttered
                // The IsDeleted property removes the data labels object from the series.
                chart.NSeries[2].DataLabels.IsDeleted = true;

                // Save the workbook
                string outputPath = "ChartDataLabelsDisabled.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
