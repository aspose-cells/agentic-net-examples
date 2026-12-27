using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace PieChartDataLabelsWrappingDemo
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

                // Populate sample data for a pie chart
                // Column A: Categories
                // Column B: Values (some long category names to demonstrate wrapping)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("Very Long Category Name That Should Wrap");
                sheet.Cells["B2"].PutValue(40);

                sheet.Cells["A3"].PutValue("Medium Length Category");
                sheet.Cells["B3"].PutValue(30);

                sheet.Cells["A4"].PutValue("Short");
                sheet.Cells["B4"].PutValue(20);

                sheet.Cells["A5"].PutValue("Another Extremely Long Category Name To Test Text Wrapping");
                sheet.Cells["B5"].PutValue(10);

                // Add a pie chart to the worksheet
                // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 7, 0, 25, 10);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // Series values are in B2:B5, categories are in A2:A5
                pieChart.NSeries.Add("B2:B5", true);
                pieChart.NSeries.CategoryData = "A2:A5";

                // Access the DataLabels of the first (and only) series
                DataLabels dataLabels = pieChart.NSeries[0].DataLabels;

                // Enable data labels to show the category name and value
                dataLabels.ShowCategoryName = true;
                dataLabels.ShowValue = true;

                // Enable text wrapping for the data labels
                dataLabels.IsTextWrapped = true;

                // Optional: Adjust other visual properties
                dataLabels.Position = LabelPositionType.OutsideEnd;
                dataLabels.BackgroundMode = BackgroundMode.Transparent;
                dataLabels.TextHorizontalAlignment = TextAlignmentType.Center;
                dataLabels.TextVerticalAlignment = TextAlignmentType.Center;

                // Set a title with a long text and enable wrapping for the title as well
                pieChart.Title.Text = "Sales Distribution by Category - Demonstrating Data Label Text Wrapping in a Pie Chart";
                pieChart.Title.IsTextWrapped = true;

                // Auto-fit rows to ensure the long category names are fully visible in the worksheet
                for (int row = 0; row <= 5; row++)
                {
                    sheet.AutoFitRow(row);
                }

                // Save the workbook
                string outputPath = "PieChartDataLabelsWrapped.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pie chart with wrapped data labels:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}