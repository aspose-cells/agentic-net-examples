// Title: Create a column chart with a secondary Y‑axis for a separate data series using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add secondary Y axis to column chart | plot profit series on secondary axis with Aspose.Cells .NET | how to display two Y axes in an Aspose.Cells column chart | set secondary value axis properties in Aspose.Cells C# example | assign different data series to primary and secondary axes in Aspose.Cells
// Tags: dual Y axis column chart Aspose.Cells | map series to additional Y axis C# | customize extra Y axis range Aspose.Cells | Aspose.Cells Excel chart with multiple Y axes | assign series to separate Y axis Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds sales and profit data, builds a column chart, places the Sales series on the primary Y‑axis and the Profit series on a secondary Y‑axis, configures titles and ranges for both axes, and saves the file as ColumnChartWithSecondaryAxis.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate sample data
        worksheet.Cells["A1"].PutValue("Month");
        worksheet.Cells["A2"].PutValue("Jan");
        worksheet.Cells["A3"].PutValue("Feb");
        worksheet.Cells["A4"].PutValue("Mar");

        worksheet.Cells["B1"].PutValue("Sales");
        worksheet.Cells["B2"].PutValue(120);
        worksheet.Cells["B3"].PutValue(150);
        worksheet.Cells["B4"].PutValue(180);

        worksheet.Cells["C1"].PutValue("Profit");
        worksheet.Cells["C2"].PutValue(30);
        worksheet.Cells["C3"].PutValue(45);
        worksheet.Cells["C4"].PutValue(60);

        // Add a column chart to the worksheet
        int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
        Chart chart = worksheet.Charts[chartIndex];

        // First series (Sales) – plotted on the primary Y‑axis
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries[0].Name = "Sales";

        // Second series (Profit) – plotted on the secondary Y‑axis
        chart.NSeries.Add("C2:C4", true);
        chart.NSeries[1].Name = "Profit";
        chart.NSeries[1].PlotOnSecondAxis = true; // Assign to secondary axis

        // Category (X) axis data
        chart.NSeries.CategoryData = "A2:A4";

        // Customize primary Y‑axis
        chart.ValueAxis.Title.Text = "Sales (Units)";
        chart.ValueAxis.MinValue = 0;
        chart.ValueAxis.MaxValue = 200;
        chart.ValueAxis.MajorUnit = 50;

        // Customize secondary Y‑axis
        chart.SecondValueAxis.IsVisible = true; // Ensure the secondary axis is shown
        chart.SecondValueAxis.Title.Text = "Profit (Units)";
        chart.SecondValueAxis.MinValue = 0;
        chart.SecondValueAxis.MaxValue = 80;
        chart.SecondValueAxis.MajorUnit = 20;

        // Optional: customize X‑axis
        chart.CategoryAxis.Title.Text = "Month";

        // Set chart title
        chart.Title.Text = "Monthly Sales and Profit";

        // Save the workbook
        string outputPath = "ColumnChartWithSecondaryAxis.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to: {outputPath}");
    }
}
