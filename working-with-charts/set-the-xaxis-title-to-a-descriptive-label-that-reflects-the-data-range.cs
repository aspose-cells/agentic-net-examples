// Title: Set a dynamic X‑axis title reflecting the month range for a column chart with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# how to add a category axis title that includes start and end month | C# create column chart with dynamic X axis label using Aspose.Cells | Set X axis title programmatically based on data range in Aspose.Cells chart | Aspose.Cells chart axis title from array values C# example | Generate Excel column chart with custom X‑axis title using Aspose.Cells
// Tags: dynamic category axis title Aspose.Cells C# | column chart X axis label from data range | Aspose.Cells set chart axis title programmatically | Excel chart axis customization Aspose.Cells | C# generate column chart with custom axis titles

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, fills month and sales data, adds a column chart, builds an X‑axis title that shows the first and last month (e.g., "Months (Jan - May)"), applies the title with custom font settings, formats the Y‑axis title, and saves the file as an XLSX using Aspose.Cells for C#.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Populate sample data
        sheet.Cells["A1"].PutValue("Month");
        sheet.Cells["B1"].PutValue("Sales");

        string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
        double[] sales = { 1200, 1500, 1800, 1300, 1700 };

        for (int i = 0; i < months.Length; i++)
        {
            sheet.Cells[i + 1, 0].PutValue(months[i]);   // Column A
            sheet.Cells[i + 1, 1].PutValue(sales[i]);   // Column B
        }

        // Add a column chart to the worksheet
        int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
        Chart chart = sheet.Charts[chartIndex];

        // Set the data source for the chart
        chart.NSeries.Add("B2:B6", true);          // Values
        chart.NSeries.CategoryData = "A2:A6";      // Categories (months)

        // Set the main chart title
        chart.Title.Text = "Monthly Sales";
        chart.Title.IsVisible = true;
        chart.Title.Font.Name = "Arial";
        chart.Title.Font.Size = 14;
        chart.Title.Font.Color = Color.DarkGreen;

        // Build a descriptive X‑axis (CategoryAxis) title that reflects the data range
        string xAxisTitle = $"Months ({months[0]} - {months[months.Length - 1]})";

        // Apply the title to the X‑axis
        chart.CategoryAxis.Title.Text = xAxisTitle;
        chart.CategoryAxis.Title.IsVisible = true;
        chart.CategoryAxis.Title.Font.Name = "Arial";
        chart.CategoryAxis.Title.Font.Size = 12;
        chart.CategoryAxis.Title.Font.Color = Color.DarkBlue;

        // Optionally, format the Y‑axis
        chart.ValueAxis.Title.Text = "Sales (USD)";
        chart.ValueAxis.Title.IsVisible = true;
        chart.ValueAxis.Title.Font.Name = "Arial";
        chart.ValueAxis.Title.Font.Size = 12;
        chart.ValueAxis.Title.Font.Color = Color.DarkRed;

        // Save the workbook
        string outputPath = "XAxisTitleExample.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
