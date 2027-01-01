using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartTitleBoldDemo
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

                // Populate sample data for the chart
                // Header
                sheet.Cells["A1"].PutValue("Quarter");
                sheet.Cells["B1"].PutValue("Revenue");

                // Data rows
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                sheet.Cells["B2"].PutValue(15000);
                sheet.Cells["B3"].PutValue(18000);
                sheet.Cells["B4"].PutValue(21000);
                sheet.Cells["B5"].PutValue(24000);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);               // Values
                chart.NSeries.CategoryData = "A2:A5";           // Categories

                // Set the chart title text
                chart.Title.Text = "Quarterly Revenue";

                // Make the title visible (it is true by default, but set explicitly)
                chart.Title.IsVisible = true;

                // Apply bold formatting to the title font
                chart.Title.Font.IsBold = true;

                // Optional: set additional font properties for better appearance
                chart.Title.Font.Size = 14;
                chart.Title.Font.Color = Color.DarkBlue;
                chart.Title.Font.Name = "Arial";

                // Save the workbook to a file
                string outputPath = "ChartTitleBold.xlsx";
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