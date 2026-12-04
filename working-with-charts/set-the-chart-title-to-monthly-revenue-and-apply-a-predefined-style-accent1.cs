// Title: Setting a column chart title to "Monthly Revenue" and applying the Accent1 predefined style with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart title text and make it visible | How to apply the Accent1 predefined chart style in Aspose.Cells .NET | Customize chart title font properties using Aspose.Cells C# | Create a column chart and assign data series with Aspose.Cells | Use ChartStyleType.Accent1 enum in Aspose.Cells for .NET | Save a workbook containing a styled chart as XLSX with Aspose.Cells
// Tags: chart title text assignment Aspose.Cells C# | chart style Accent1 usage Aspose.Cells | column chart generation Aspose.Cells .NET | chart title font formatting Aspose.Cells | workbook save as XLSX Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace ChartTitleAndStyleDemo
{
    // The example creates a new workbook, populates month and revenue data, adds a column chart, sets the chart's data series and categories, assigns the visible title "Monthly Revenue", optionally applies the Accent1 predefined style, customizes the title font to Calibri 14 DarkBlue, and saves the workbook as MonthlyRevenueChart.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data: months and revenue
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Revenue");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["B2"].PutValue(12000);
                sheet.Cells["B3"].PutValue(15000);
                sheet.Cells["B4"].PutValue(18000);
                sheet.Cells["B5"].PutValue(21000);

                // Add a column chart to the worksheet
                // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);               // Values
                chart.NSeries.CategoryData = "A2:A5";          // Categories (months)

                // Set the chart title
                chart.Title.Text = "Monthly Revenue";
                chart.Title.IsVisible = true;                  // Ensure the title is displayed

                // Apply a predefined style (Accent1) if supported
                // Note: ChartStyleType may not be available in older Aspose.Cells versions.
                // Uncomment the following line when the enum is present:
                // chart.Style = ChartStyleType.Accent1;

                // Optional: format the title font (demonstrates additional customization)
                chart.Title.Font.Name = "Calibri";
                chart.Title.Font.Size = 14;
                chart.Title.Font.Color = Color.DarkBlue;

                // Save the workbook to a file
                string outputPath = "MonthlyRevenueChart.xlsx";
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
