using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AddSecondaryAxisExample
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
                Cells cells = sheet.Cells;

                // Populate sample data
                // Column A – Categories (e.g., Months)
                cells["A1"].PutValue("Month");
                cells["A2"].PutValue("Jan");
                cells["A3"].PutValue("Feb");
                cells["A4"].PutValue("Mar");
                cells["A5"].PutValue("Apr");

                // Column B – Units Sold (primary axis)
                cells["B1"].PutValue("Units Sold");
                cells["B2"].PutValue(120);
                cells["B3"].PutValue(150);
                cells["B4"].PutValue(180);
                cells["B5"].PutValue(200);

                // Column C – Revenue (secondary axis)
                cells["C1"].PutValue("Revenue");
                cells["C2"].PutValue(30000);
                cells["C3"].PutValue(37500);
                cells["C4"].PutValue(45000);
                cells["C5"].PutValue(50000);

                // Add a bar chart (Clustered Bar)
                int chartIndex = sheet.Charts.Add(ChartType.Bar, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // First series – Units Sold (primary axis)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Units Sold";

                // Second series – Revenue (will be plotted on secondary axis)
                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Revenue";

                // Assign categories
                chart.NSeries.CategoryData = "A2:A5";

                // Plot the revenue series on the secondary value axis
                chart.NSeries[1].PlotOnSecondAxis = true;

                // Ensure the secondary value axis is visible and give it a title
                Axis secondaryValueAxis = chart.SecondValueAxis;
                secondaryValueAxis.IsVisible = true;
                secondaryValueAxis.Title.Text = "Revenue (USD)";
                secondaryValueAxis.Title.Font.Size = 10;
                secondaryValueAxis.Title.Font.IsBold = true;

                // Optionally customize the primary axis title
                chart.ValueAxis.Title.Text = "Units Sold";
                chart.ValueAxis.Title.Font.Size = 10;
                chart.ValueAxis.Title.Font.IsBold = true;

                // Set chart title
                chart.Title.Text = "Units Sold vs Revenue";
                chart.Title.Font.Size = 12;
                chart.Title.Font.IsBold = true;

                // Show legend
                chart.ShowLegend = true;

                // Save the workbook
                string outputPath = "BarChartWithSecondaryAxis.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}