using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace WaterfallChartDemo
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

                // Populate data for the waterfall chart
                // Column A: Category names
                // Column B: Values (positive for increase, negative for decrease)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("Start");
                sheet.Cells["B2"].PutValue(100);   // Starting point

                sheet.Cells["A3"].PutValue("Revenue");
                sheet.Cells["B3"].PutValue(150);   // Increase

                sheet.Cells["A4"].PutValue("Cost");
                sheet.Cells["B4"].PutValue(-50);   // Decrease

                sheet.Cells["A5"].PutValue("Profit");
                sheet.Cells["B5"].PutValue(200);   // Total (will be marked as total)

                // Add a Waterfall chart
                int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series and categories
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Set chart title
                chart.Title.Text = "Waterfall Chart with Custom Colors";

                // Customize colors for Increase, Decrease, and Total columns
                for (int i = 0; i < chart.NSeries[0].Points.Count; i++)
                {
                    // Retrieve the underlying value to decide the point type
                    double value = sheet.Cells[i + 2, 1].DoubleValue; // B column (zero‑based index)

                    // Apply custom colors based on the point type
                    if (i == chart.NSeries[0].Points.Count - 1) // Last point is the total
                    {
                        chart.NSeries[0].Points[i].Area.ForegroundColor = Color.DarkBlue;
                    }
                    else if (value >= 0)
                    {
                        chart.NSeries[0].Points[i].Area.ForegroundColor = Color.Green;
                    }
                    else
                    {
                        chart.NSeries[0].Points[i].Area.ForegroundColor = Color.Red;
                    }
                }

                // Save the workbook to a file
                string outputPath = "WaterfallChart.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Waterfall chart created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the waterfall chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}