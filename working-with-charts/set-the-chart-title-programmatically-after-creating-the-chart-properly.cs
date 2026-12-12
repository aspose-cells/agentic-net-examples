// Title: Set and format a column chart title programmatically with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set column chart title text | Make chart title visible in an Excel file using Aspose.Cells | Customize chart title font size and color with Aspose.Cells .NET | Center align a chart title in a column chart via Aspose.Cells | Add axis titles and chart title to a column chart in C# Aspose.Cells example
// Tags: Aspose.Cells chart title Text property C# | Aspose.Cells column chart title formatting options | Aspose.Cells chart title visibility setting | Aspose.Cells chart title font style customization | Aspose.Cells add axis titles to chart C# | Aspose.Cells create column chart .NET

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, fills it with sample data, adds a column chart, assigns series and categories, then sets the chart title text, makes it visible, and customizes its font, size, color, and alignment before saving the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Month");
            worksheet.Cells["B1"].PutValue("Sales");
            worksheet.Cells["A2"].PutValue("Jan");
            worksheet.Cells["A3"].PutValue("Feb");
            worksheet.Cells["A4"].PutValue("Mar");
            worksheet.Cells["B2"].PutValue(120);
            worksheet.Cells["B3"].PutValue(150);
            worksheet.Cells["B4"].PutValue(180);

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Define the data range for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Set the chart title programmatically
            chart.Title.Text = "Quarterly Sales Report";
            chart.Title.IsVisible = true;
            chart.Title.Font.Name = "Calibri";
            chart.Title.Font.Size = 14;
            chart.Title.Font.Color = Color.DarkBlue;
            chart.Title.TextHorizontalAlignment = TextAlignmentType.Center;

            // (Optional) Set axis titles for completeness
            chart.CategoryAxis.Title.Text = "Month";
            chart.CategoryAxis.Title.IsVisible = true;
            chart.ValueAxis.Title.Text = "Units Sold";
            chart.ValueAxis.Title.IsVisible = true;

            // Save the workbook to a file
            string outputPath = "ChartTitleDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
