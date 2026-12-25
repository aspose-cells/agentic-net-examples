using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate sample data for the chart
        worksheet.Cells["A1"].PutValue("Category");
        worksheet.Cells["B1"].PutValue("Value");
        worksheet.Cells["A2"].PutValue("A");
        worksheet.Cells["A3"].PutValue("B");
        worksheet.Cells["A4"].PutValue("C");
        worksheet.Cells["B2"].PutValue(50);
        worksheet.Cells["B3"].PutValue(120);
        worksheet.Cells["B4"].PutValue(180);

        // Add a column chart to the worksheet
        int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
        Chart chart = worksheet.Charts[chartIndex];

        // Set the data range for the chart
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Access the vertical (value) axis and set fixed scaling
        Axis valueAxis = chart.ValueAxis;
        valueAxis.IsAutomaticMinValue = false;
        valueAxis.MinValue = 0;          // Minimum value
        valueAxis.IsAutomaticMaxValue = false;
        valueAxis.MaxValue = 200;        // Maximum value

        // Optional: define a major unit for clearer tick marks
        valueAxis.IsAutomaticMajorUnit = false;
        valueAxis.MajorUnit = 25;

        // Save the workbook with the chart
        string outputPath = "ChartWithFixedAxis.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to '{outputPath}' with vertical axis fixed between 0 and 200.");
    }
}