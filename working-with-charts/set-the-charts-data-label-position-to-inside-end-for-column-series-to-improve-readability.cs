using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace ChartDataLabelPositionDemo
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

                // Populate sample data for the column chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Quarterly Sales";

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Access the first (and only) series
                Series series = chart.NSeries[0];

                // Configure the data labels
                DataLabels dataLabels = series.DataLabels;
                dataLabels.ShowValue = true;               // Show the numeric value
                dataLabels.ShowCategoryName = false;       // Hide category name
                dataLabels.ShowSeriesName = false;         // Hide series name
                dataLabels.Position = LabelPositionType.InsideEnd; // Set position to Inside End

                // Optional: customize appearance
                dataLabels.Font.Color = Color.White;
                dataLabels.Font.IsBold = true;
                dataLabels.BackgroundMode = BackgroundMode.Transparent;

                // Save the workbook to a file
                string outputPath = "ChartDataLabelPositionDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data label position set to Inside End for the column series.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}