// Title: Hide the background fill of data labels in a doughnut chart with Aspose.Cells for C#
// Common Searches: Aspose.Cells C# set doughnut chart data label background to transparent | how to remove data label fill from Excel doughnut chart using Aspose.Cells | C# Aspose.Cells disable background color of chart data labels | transparent data labels for doughnut chart in .NET with Aspose.Cells | remove label background in Excel doughnut chart programmatically C#
// Tags: aspocells doughnut chart data label background mode | c# set chart data label fill transparent | excel doughnut chart label background removal aspocells | aspocells chart data labels transparency | disable chart data label background fill c#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DisableDoughnutDataLabelBackground
{
    // The example creates a workbook, adds sample data, inserts a doughnut chart, enables value data labels, sets the DataLabels.BackgroundMode to Transparent to hide the label fill, positions labels centrally, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the doughnut chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["A4"].PutValue("Cherries");

                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["B4"].PutValue(25);

                // Add a doughnut chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Doughnut, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // Access the first series' DataLabels
                Series series = chart.NSeries[0];
                DataLabels dataLabels = series.DataLabels;

                // Enable data labels to show values
                dataLabels.ShowValue = true;

                // Disable the background fill of data labels
                // Transparent background makes the fill invisible
                dataLabels.BackgroundMode = BackgroundMode.Transparent;

                // Optional: improve readability
                dataLabels.Position = LabelPositionType.Center;
                dataLabels.IsAutoText = true;

                // Save the workbook
                string outputPath = "DoughnutChartDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
