// Title: How to add bold 12‑point titles to the X and Y axes of a column chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set bold axis title font size 12 for column chart | Add X axis and Y axis titles to Excel chart using Aspose.Cells .NET | Formatting chart axis titles with Arial bold in Aspose.Cells C# | Create column chart with custom axis titles in Aspose.Cells for .NET | Set visible axis titles and font style in Aspose.Cells chart programmatically
// Tags: Aspose.Cells chart axis title styling | column chart axis title bold font | set axis title font size Aspose.Cells | C# configure chart axis titles in Aspose.Cells | Aspose.Cells chart formatting axis labels

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

// This C# example creates a workbook, populates sample data, adds a column chart, and configures both the X (category) and Y (value) axes with visible titles using Arial 12‑point bold formatting via Aspose.Cells before saving the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Optional: set a chart title
            chart.Title.Text = "Sample Chart";
            chart.Title.IsVisible = true;

            // ----- Configure X (Category) Axis Title -----
            chart.CategoryAxis.Title.Text = "Categories";
            chart.CategoryAxis.Title.IsVisible = true;
            chart.CategoryAxis.Title.Font.Name = "Arial";
            chart.CategoryAxis.Title.Font.Size = 12;
            chart.CategoryAxis.Title.Font.IsBold = true;

            // ----- Configure Y (Value) Axis Title -----
            chart.ValueAxis.Title.Text = "Values";
            chart.ValueAxis.Title.IsVisible = true;
            chart.ValueAxis.Title.Font.Name = "Arial";
            chart.ValueAxis.Title.Font.Size = 12;
            chart.ValueAxis.Title.Font.IsBold = true;

            // Save the workbook to a file
            string outputPath = "AxisTitles_Output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
