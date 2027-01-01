using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsPieChartDataLabels
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pie chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["A4"].PutValue("Cherries");
                sheet.Cells["A5"].PutValue("Dates");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(20);
                sheet.Cells["B5"].PutValue(10);

                // Add a pie chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 7, 0, 25, 10);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                // Series values (B2:B5) and categories (A2:A5)
                pieChart.NSeries.Add("B2:B5", true);
                pieChart.NSeries.CategoryData = "A2:A5";

                // Access the first (and only) series
                Series series = pieChart.NSeries[0];

                // Configure data labels to show percentages with one decimal place
                DataLabels dataLabels = series.DataLabels;
                dataLabels.ShowPercentage = true;          // Enable percentage display
                dataLabels.ShowValue = false;              // Hide raw values
                dataLabels.Position = LabelPositionType.OutsideEnd; // Position outside the slice
                dataLabels.IsAutoText = false;             // Allow custom number format
                dataLabels.NumberFormat = "0.0%";          // One decimal place percentage

                // Optional: customize appearance
                dataLabels.Font.IsBold = true;
                dataLabels.Font.Color = System.Drawing.Color.DarkBlue;

                // Save the workbook to a file
                string outputPath = "PieChartWithPercentageLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pie chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}