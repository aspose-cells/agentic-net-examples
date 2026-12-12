// Title: Add a bold Arial label inside a column chart with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add a text label inside a chart area | How to set Arial 12 bold font for a chart label using Aspose.Cells .NET | Insert a label shape into a column chart with Aspose.Cells example | C# code to position and format a chart label in Aspose.Cells | Aspose.Cells chart annotation with custom font and size | Add and style a label inside a chart using Aspose.Cells for .NET
// Tags: add label to chart Aspose.Cells | chart label font formatting Aspose.Cells .NET | custom chart annotation C# Aspose.Cells | set Arial bold font for chart shape Aspose.Cells | position label inside chart Aspose.Cells | column chart label insertion Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// Demonstrates creating a workbook, populating data, adding a column chart, inserting a label inside the chart area, and configuring the label's text to use Arial 12‑point bold font before saving as ChartWithLabel.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate sample data for the chart
        worksheet.Cells["A1"].PutValue("Category");
        worksheet.Cells["A2"].PutValue("A");
        worksheet.Cells["A3"].PutValue("B");
        worksheet.Cells["A4"].PutValue("C");
        worksheet.Cells["B1"].PutValue("Value");
        worksheet.Cells["B2"].PutValue(10);
        worksheet.Cells["B3"].PutValue(20);
        worksheet.Cells["B4"].PutValue(30);

        // Add a column chart to the worksheet
        int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
        Chart chart = worksheet.Charts[chartIndex];
        chart.SetChartDataRange("A1:B4", true);
        chart.Title.Text = "Sample Chart";

        try
        {
            // Add a label inside the chart.
            // The parameters are in units of 1/4000 of the chart area.
            // Adjust these values as needed for positioning and size.
            int top = 1000;   // vertical offset
            int left = 1000;  // horizontal offset
            int height = 2000;
            int width = 4000;
            Label label = chart.Shapes.AddLabelInChart(top, left, height, width);

            // Set label text
            label.Text = "Chart Label";

            // Configure font: Arial, size 12, bold
            label.Font.Name = "Arial";
            label.Font.Size = 12;
            label.Font.IsBold = true;

            // Optional: set font color
            label.Font.Color = System.Drawing.Color.Black;

            Console.WriteLine("Label added to chart successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error adding label to chart: " + ex.Message);
            // Rethrow if you want the program to fail
            throw;
        }

        // Save the workbook
        string outputPath = "ChartWithLabel.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to '{outputPath}'.");
    }
}
